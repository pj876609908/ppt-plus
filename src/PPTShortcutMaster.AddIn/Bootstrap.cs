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
                        "插件引导完成，基目录：{0}", AssemblyResolver.BaseDirectory));
            }
            catch
            {
                // 引导期日志失败不能阻止加载
            }
        }
    }
}
