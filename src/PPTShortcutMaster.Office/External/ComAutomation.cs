using System;
using System.Collections.Generic;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using PPTShortcutMaster.Core.External;
using PPTShortcutMaster.Core.Json;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.Office.External
{
    /// <summary>
    /// 第三方 COM 自动化调用器（2.0 规划 §4.5）。
    ///
    /// 只调用插件**主动公开**的 Automation Object / 方法，不猜测私有接口。
    /// 所有异常都被隔离为可读结果，绝不让 COMException 穿透到键盘钩子或消息循环。
    /// </summary>
    public static class ComAutomationInvoker
    {
        private const string LogSource = "ComAutomation";

        /// <summary>把配置里的 JSON 数组转换为调用参数。</summary>
        public static bool TryParseArguments(string argumentsJson, out object[] args, out string error)
        {
            args = new object[0];
            error = null;
            if (string.IsNullOrWhiteSpace(argumentsJson)) return true;

            JsonValue root;
            if (!JsonParser.TryParse(argumentsJson, out root, out error))
            {
                error = "参数不是合法 JSON：" + error;
                return false;
            }
            JsonArray array = root as JsonArray;
            if (array == null)
            {
                error = "参数必须是 JSON 数组，例如 [\"slide\", 1]；无参数时留空。";
                return false;
            }

            List<object> list = new List<object>();
            foreach (JsonValue item in array) list.Add(ToClrValue(item));
            args = list.ToArray();
            return true;
        }

        private static object ToClrValue(JsonValue value)
        {
            if (value == null) return null;
            JsonString s = value as JsonString;
            if (s != null) return s.Value;
            JsonBool b = value as JsonBool;
            if (b != null) return b.Value;
            JsonNumber n = value as JsonNumber;
            if (n != null)
            {
                // 整数优先，避免 COM 把 2.0 当成 double 而拒绝 int 参数
                if (Math.Abs(n.Value - Math.Round(n.Value)) < double.Epsilon)
                    return (int)n.Value;
                return n.Value;
            }
            JsonObject o = value as JsonObject;
            if (o != null)
            {
                Dictionary<string, object> dict = new Dictionary<string, object>(StringComparer.OrdinalIgnoreCase);
                foreach (KeyValuePair<string, JsonValue> kv in o) dict[kv.Key] = ToClrValue(kv.Value);
                return dict;
            }
            JsonArray a = value as JsonArray;
            if (a != null)
            {
                List<object> list = new List<object>();
                foreach (JsonValue item in a) list.Add(ToClrValue(item));
                return list.ToArray();
            }
            return null;
        }

        /// <summary>
        /// 解析第三方加载项的 Automation Object。先走 COMAddIn.Object（同一实例），
        /// 失败再退回 Type.GetTypeFromProgID（可能新建实例，诊断里会标明）。
        /// </summary>
        public static bool TryResolveObject(
            PowerPointSession session,
            string progId,
            out object target,
            out string how,
            out string error)
        {
            target = null;
            how = null;
            error = null;

            if (session == null || !session.IsConnected)
            {
                error = "PowerPoint 会话不可用。";
                return false;
            }

            target = session.TryGetComAddInAutomationObject(progId, out error);
            if (target != null)
            {
                how = "COMAddIn.Object（同一加载项实例）";
                return true;
            }

            // 回退：ProgID 直接激活。可能创建独立实例，效果取决于插件实现。
            string fallbackError;
            target = TryCreateFromProgId(progId, out fallbackError);
            if (target != null)
            {
                how = "Type.GetTypeFromProgID（可能为新实例，注意状态不同步）";
                error = null;
                LogService.Instance.Warning(LogSource,
                    "加载项 " + progId + " 未通过 COMAddIn.Object 暴露对象，已回退到 ProgID 激活。");
                return true;
            }

            error = (error ?? string.Empty) +
                    (string.IsNullOrEmpty(fallbackError) ? string.Empty : " 回退也失败：" + fallbackError);
            return false;
        }

        private static object TryCreateFromProgId(string progId, out string error)
        {
            error = null;
            try
            {
                Type type = Type.GetTypeFromProgID(progId, false);
                if (type == null)
                {
                    error = "系统未注册 ProgID \"" + progId + "\"。";
                    return null;
                }
                return Activator.CreateInstance(type);
            }
            catch (Exception ex)
            {
                error = "按 ProgID 激活失败：" + ex.Message;
                return null;
            }
        }

        /// <summary>
        /// 静态探测方法是否存在。对纯 IDispatch 的 __ComObject 无法反射出成员，
        /// 此时返回 inspectable=false（调用方降级为「请测试执行」而不是谎报不存在）。
        /// </summary>
        public static bool TryProbeMethod(object target, string methodName, out bool inspectable, out string error)
        {
            inspectable = false;
            error = null;
            if (target == null) { error = "Automation Object 为空。"; return false; }
            if (string.IsNullOrWhiteSpace(methodName)) { error = "方法名为空。"; return false; }

            try
            {
                Type type = target.GetType();
                if (type.FullName == "System.__ComObject")
                {
                    error = "对象是纯 IDispatch（__ComObject），无法静态枚举方法，请在测试执行时验证。";
                    return false;
                }
                inspectable = true;
                MethodInfo method = type.GetMethod(methodName,
                    BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase);
                if (method == null)
                {
                    error = "对象上找不到公开方法 \"" + methodName + "\"。";
                    return false;
                }
                return true;
            }
            catch (Exception ex)
            {
                error = "探测方法失败：" + ex.Message;
                return false;
            }
        }

        /// <summary>通过 IDispatch/反射调用方法。参数错误、权限问题、插件内部异常都被隔离。</summary>
        public static bool TryInvoke(object target, string methodName, object[] args, out string error, out object returnValue)
        {
            error = null;
            returnValue = null;
            if (target == null) { error = "Automation Object 为空。"; return false; }
            if (string.IsNullOrWhiteSpace(methodName)) { error = "方法名为空。"; return false; }

            try
            {
                returnValue = target.GetType().InvokeMember(
                    methodName,
                    BindingFlags.InvokeMethod | BindingFlags.Public | BindingFlags.Instance | BindingFlags.IgnoreCase,
                    null,
                    target,
                    args ?? new object[0]);
                return true;
            }
            catch (TargetInvocationException ex)
            {
                Exception inner = ex.InnerException ?? ex;
                error = "第三方方法抛出异常（" + inner.GetType().Name + "）：" + inner.Message;
                LogService.Instance.Warning(LogSource, error, inner);
                return false;
            }
            catch (COMException ex)
            {
                error = string.Format(CultureInfo.InvariantCulture,
                    "COM 调用失败 (0x{0:X8})：{1}", ex.ErrorCode, ex.Message);
                LogService.Instance.Warning(LogSource, error, ex);
                return false;
            }
            catch (Exception ex)
            {
                error = "调用失败：" + ex.Message;
                LogService.Instance.Warning(LogSource, error, ex);
                return false;
            }
        }
    }

    /// <summary>第三方加载项发现（2.0 规划 §4.5）。</summary>
    public sealed class ComAddInDiscovery
    {
        private readonly PowerPointSession _session;

        public ComAddInDiscovery(PowerPointSession session)
        {
            _session = session;
        }

        public List<PowerPointSession.ComAddInInfo> List()
        {
            return _session != null ? _session.GetComAddIns() : new List<PowerPointSession.ComAddInInfo>();
        }

        /// <summary>只列出连接中且公开 Automation Object 的加载项，供添加 COM 命令时选择。</summary>
        public List<PowerPointSession.ComAddInInfo> ListAutomationCapable()
        {
            List<PowerPointSession.ComAddInInfo> result = new List<PowerPointSession.ComAddInInfo>();
            foreach (PowerPointSession.ComAddInInfo info in List())
                if (info.Connected && info.ExposesAutomationObject) result.Add(info);
            return result;
        }

        public string Describe()
        {
            List<PowerPointSession.ComAddInInfo> list = List();
            if (list.Count == 0) return "未发现已注册的 COM 加载项（或当前 Office 不允许枚举）。";
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            sb.Append("COM 加载项 ").Append(list.Count).Append(" 个：");
            foreach (PowerPointSession.ComAddInInfo info in list)
            {
                sb.Append("\r\n  ").Append(info.ProgId)
                  .Append(info.Connected ? "（已加载" : "（未加载")
                  .Append(info.ExposesAutomationObject ? "，公开 Automation Object）" : "）");
                if (!string.IsNullOrEmpty(info.Description)) sb.Append(" — ").Append(info.Description);
                if (!string.IsNullOrEmpty(info.Error)) sb.Append(" [").Append(info.Error).Append(']');
            }
            return sb.ToString();
        }
    }
}
