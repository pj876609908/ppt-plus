using System;
using System.IO;
using System.Reflection;
using System.Globalization;

namespace PPTShortcutMaster.AddIn
{
    /// <summary>
    /// 依赖程序集解析。
    ///
    /// 为什么必需：COM 加载项 DLL 通过 CodeBase 被 CLR 加载进 POWERPNT.EXE，
    /// 而 Fusion 的程序集探测基目录（AppBase）是 PowerPoint 的安装目录，不是本插件目录。
    /// 因此 PPTShortcutMaster.Core / PPTShortcutMaster.Office 这类同目录依赖
    /// 会解析失败，加载项直接静默不加载。这里把探测路径改回插件自身目录。
    /// </summary>
    internal static class AssemblyResolver
    {
        private static string _baseDir;
        private static bool _installed;
        private static readonly object _lock = new object();

        public static string BaseDirectory { get { return _baseDir; } }

        public static void Install()
        {
            lock (_lock)
            {
                if (_installed) return;
                _installed = true;

                _baseDir = ResolveBaseDirectory();
                AppDomain.CurrentDomain.AssemblyResolve += OnAssemblyResolve;
            }
        }

        private static string ResolveBaseDirectory()
        {
            try
            {
                Assembly asm = typeof(AssemblyResolver).Assembly;
                string location = asm.Location;
                if (!string.IsNullOrEmpty(location) && File.Exists(location))
                    return Path.GetDirectoryName(location);

                // Location 为空（阴影复制等场景）时退回 CodeBase
                string codeBase = asm.CodeBase;
                if (!string.IsNullOrEmpty(codeBase))
                {
                    Uri uri = new Uri(codeBase);
                    if (uri.IsFile) return Path.GetDirectoryName(uri.LocalPath);
                }
            }
            catch
            {
            }
            return AppDomain.CurrentDomain.BaseDirectory;
        }

        private static Assembly OnAssemblyResolve(object sender, ResolveEventArgs args)
        {
            if (args == null || string.IsNullOrEmpty(args.Name) || string.IsNullOrEmpty(_baseDir))
                return null;

            try
            {
                AssemblyName name = new AssemblyName(args.Name);

                // 资源附属程序集（本地化）不在插件目录里，交回默认解析
                if (name.Name.EndsWith(".resources", StringComparison.OrdinalIgnoreCase))
                    return null;

                string candidate = Path.Combine(_baseDir, name.Name + ".dll");
                if (File.Exists(candidate))
                {
                    return Assembly.LoadFrom(candidate);
                }
            }
            catch
            {
                // 解析失败必须返回 null，让 CLR 继续走默认探测
            }
            return null;
        }
    }

    /// <summary>
    /// 加载引导。
    ///
    /// 关键约束：Connect 的静态构造函数只能调用本方法，且本方法体内不得直接引用
    /// Core / Office 程序集里的类型。原因是 JIT 在编译方法体时就会解析方法中出现的
    /// 所有类型标记——如果在装好解析器之前 JIT 到引用 Core 的代码，解析器就来不及生效。
    /// 因此把"会引用外部程序集"的部分拆到另一个带 NoInlining 的方法里，
    /// 它的 JIT 发生在解析器安装之后。
    /// </summary>
    internal static class Bootstrap
    {
        public static void Initialize()
        {
            AssemblyResolver.Install();
            AfterResolverInstalled();
        }

        [System.Runtime.CompilerServices.MethodImpl(
            System.Runtime.CompilerServices.MethodImplOptions.NoInlining)]
        private static void AfterResolverInstalled()
        {
            try
            {
                Core.Logging.LogService.Instance.Info("Bootstrap",
                    string.Format(CultureInfo.InvariantCulture,
                        "插件引导完成，基目录：{0}，宿主进程：{1}",
                        AssemblyResolver.BaseDirectory, DescribeHost()));
            }
            catch
            {
                // 引导期日志失败不能阻止加载
            }

            try
            {
                if (IsOfficeHost() && ExceptionTracingRequested()) InstallExceptionTracing();
            }
            catch
            {
                // 诊断功能失败同样不能阻止加载
            }
        }

        /// <summary>
        /// 首次机会异常跟踪（诊断模式）。
        ///
        /// 为什么需要它：加载项最难查的一类故障是 Office 侧**静默放弃**——
        /// CoCreateInstance 成功、静态构造函数照跑，然后一个回调都不来，
        /// 没有异常、没有事件日志、LoadBehavior 被悄悄改掉。
        /// 若失败发生在托管代码里（哪怕是 OnConnection 的参数编组阶段，
        /// 那时代码还没进入方法体），FirstChanceException 是唯一能看见它的地方。
        ///
        /// 默认关闭：宿主进程里其他加载项也会抛出大量**已被捕获**的异常，
        /// 常态开启会把日志冲掉。开启方式二选一：
        ///   · 环境变量 PPTSM_TRACE_EXCEPTIONS=1
        ///   · 存在文件 %AppData%\PPTShortcutMaster\trace-exceptions
        /// tools\verify.ps1 会自动创建后者。
        /// </summary>
        private static int _tracedCount;
        private const int MaxTracedExceptions = 80;

        // 防重入：如果写日志本身抛异常，FirstChanceException 会再次触发，
        // 没有这个标志就会无限递归直到栈溢出——那会直接带走 PowerPoint。
        [ThreadStatic]
        private static bool _inHandler;

        private static void InstallExceptionTracing()
        {
            AppDomain.CurrentDomain.FirstChanceException += OnFirstChanceException;
            Core.Logging.LogService.Instance.Info("Bootstrap",
                "已启用首次机会异常跟踪（诊断模式，最多记录 " + MaxTracedExceptions + " 条）。");
        }

        private static void OnFirstChanceException(object sender,
            System.Runtime.ExceptionServices.FirstChanceExceptionEventArgs e)
        {
            // 这个回调运行在抛异常的线程上，任何情况下都不能自己再抛
            if (_inHandler) return;
            _inHandler = true;
            try
            {
                if (e == null || e.Exception == null) return;
                if (System.Threading.Interlocked.Increment(ref _tracedCount) > MaxTracedExceptions) return;

                Exception ex = e.Exception;
                Core.Logging.LogService.Instance.Warning("FirstChance",
                    ex.GetType().FullName + ": " + ex.Message + StackOf(ex));
            }
            catch
            {
            }
            finally
            {
                _inHandler = false;
            }
        }

        /// <summary>
        /// 附上异常栈。
        ///
        /// 一开始这里只摘出含 "PPTShortcutMaster" 的帧，想减少噪音——但那恰好把最
        /// 有价值的一类证据过滤掉了：当 Office 通过 IDispatch 调我们的对象失败时，
        /// 抛出点在 CLR 的互操作层，栈里根本没有本插件的帧，日志就只剩一句
        /// "DISP_E_BADINDEX"，看不出是谁在调、调的什么。所以保留完整栈并截断。
        /// </summary>
        private static string StackOf(Exception ex)
        {
            const int maxChars = 1800;
            try
            {
                string stack = ex.StackTrace;
                if (string.IsNullOrEmpty(stack)) return " (无托管栈：异常来自原生互操作层)";
                if (stack.Length <= maxChars) return Environment.NewLine + Indent(stack);
                return Environment.NewLine + Indent(stack.Substring(0, maxChars)) +
                       Environment.NewLine + "      …（已截断）";
            }
            catch
            {
                return string.Empty;
            }
        }

        private static string Indent(string stack)
        {
            System.Text.StringBuilder sb = new System.Text.StringBuilder();
            foreach (string raw in stack.Split('\n'))
            {
                string line = raw.TrimEnd();
                if (line.Length == 0) continue;
                sb.Append("      ").Append(line.TrimStart()).Append(Environment.NewLine);
            }
            return sb.ToString().TrimEnd();
        }

        private static bool IsOfficeHost()
        {
            try
            {
                return string.Equals(System.Diagnostics.Process.GetCurrentProcess().ProcessName,
                    "POWERPNT", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
            }
        }

        private static bool ExceptionTracingRequested()
        {
            try
            {
                string v = Environment.GetEnvironmentVariable("PPTSM_TRACE_EXCEPTIONS");
                if (!string.IsNullOrEmpty(v) && v != "0") return true;
                return File.Exists(Path.Combine(Core.Config.AppPaths.Root, "trace-exceptions"));
            }
            catch
            {
                return false;
            }
        }

        /// <summary>
        /// 宿主进程标识。
        ///
        /// 为什么必须记：Connect 的静态构造函数在**任何**创建 CCW 的进程里都会跑——
        /// 不只是 POWERPNT.EXE。用 PowerShell / 测试 / 扫描工具 LoadFrom 这个 DLL 再
        /// CreateInstance，同样会留下一行「插件引导完成」。少了宿主名，日志里这一行
        /// 就会被误读成"PowerPoint 加载过了"，而实际上 Office 一个回调都没调。
        /// 这是本项目最难自查的一类假象，所以把它写进每一条引导日志。
        /// </summary>
        private static string DescribeHost()
        {
            try
            {
                System.Diagnostics.Process p = System.Diagnostics.Process.GetCurrentProcess();
                bool office = string.Equals(p.ProcessName, "POWERPNT", StringComparison.OrdinalIgnoreCase);
                return string.Format(CultureInfo.InvariantCulture,
                    "{0}（PID {1}）{2}", p.ProcessName, p.Id,
                    office ? string.Empty : " ← 不是 PowerPoint，本次引导与插件在 Office 中的加载无关");
            }
            catch
            {
                return "未知";
            }
        }
    }
}
