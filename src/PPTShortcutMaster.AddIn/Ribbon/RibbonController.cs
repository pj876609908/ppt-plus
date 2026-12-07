using System;
using System.IO;
using System.Reflection;
using System.Text;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.AddIn.Ribbon
{
    /// <summary>功能区 XML 提供器。</summary>
    internal static class RibbonController
    {
        private const string LogSource = "Ribbon";
        private const string ResourceName = "PPTShortcutMaster.AddIn.Ribbon.xml";

        private static string _cached;

        /// <summary>
        /// 返回自定义功能区 XML。
        /// 读取失败时返回空字符串——PowerPoint 会忽略空 UI 而不是崩溃，
        /// 这样即使资源出问题，快捷键功能本身仍然可用。
        /// </summary>
        public static string GetCustomUI()
        {
            if (_cached != null) return _cached;
            try
            {
                Assembly asm = typeof(RibbonController).Assembly;
                using (Stream s = asm.GetManifestResourceStream(ResourceName))
                {
                    if (s == null)
                    {
                        LogService.Instance.Error(LogSource, "未找到内嵌资源 " + ResourceName);
                        _cached = string.Empty;
                        return _cached;
                    }
                    using (StreamReader sr = new StreamReader(s, Encoding.UTF8))
                    {
                        _cached = sr.ReadToEnd();
                    }
                }
            }
            catch (Exception ex)
            {
                LogService.Instance.Error(LogSource, "读取功能区 XML 失败", ex);
                _cached = string.Empty;
            }
            return _cached;
        }
    }
}
