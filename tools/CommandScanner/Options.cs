using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using PPTShortcutMaster.Core.Config;

namespace PPTShortcutMaster.Tools.CommandScanner
{
    /// <summary>命令行参数。帮助文本用 ASCII，避免控制台代码页导致乱码。</summary>
    internal sealed class Options
    {
        public string CatalogPath;
        public string OutputPath;
        public string ReportPath;
        public bool Launch;
        public bool Verbose;
        public bool ShowHelp;
        public int SleepBetweenMs;
        public List<string> ExecuteIds = new List<string>();

        public static Options Parse(string[] args)
        {
            Options o = new Options();
            o.CatalogPath = FindDefaultCatalog();
            o.OutputPath = AppPaths.VerificationFile;
            o.SleepBetweenMs = 0;

            for (int i = 0; i < args.Length; i++)
            {
                string a = args[i];
                if (a == null) continue;

                if (a == "-?" || a == "-h" || a == "--help") { o.ShowHelp = true; return o; }
                else if (a == "--launch") o.Launch = true;
                else if (a == "-v" || a == "--verbose") o.Verbose = true;
                else if (a == "--in" || a == "--catalog") o.CatalogPath = RequireValue(args, ref i, a);
                else if (a == "--out") o.OutputPath = RequireValue(args, ref i, a);
                else if (a == "--report") o.ReportPath = RequireValue(args, ref i, a);
                else if (a == "--sleep")
                {
                    int ms;
                    if (!int.TryParse(RequireValue(args, ref i, a), NumberStyles.Integer,
                            CultureInfo.InvariantCulture, out ms))
                        throw new ArgumentException("--sleep expects an integer (milliseconds).");
                    o.SleepBetweenMs = Math.Max(0, ms);
                }
                else if (a == "--execute")
                {
                    string list = RequireValue(args, ref i, a);
                    foreach (string id in list.Split(','))
                    {
                        string t = id.Trim();
                        if (t.Length > 0) o.ExecuteIds.Add(t);
                    }
                }
                else if (a.StartsWith("--execute=", StringComparison.Ordinal))
                {
                    foreach (string id in a.Substring("--execute=".Length).Split(','))
                    {
                        string t = id.Trim();
                        if (t.Length > 0) o.ExecuteIds.Add(t);
                    }
                }
                else
                {
                    throw new ArgumentException("Unknown argument: " + a);
                }
            }

            o.CatalogPath = Path.GetFullPath(o.CatalogPath);
            o.OutputPath = Path.GetFullPath(o.OutputPath);
            if (!string.IsNullOrEmpty(o.ReportPath)) o.ReportPath = Path.GetFullPath(o.ReportPath);
            return o;
        }

        private static string RequireValue(string[] args, ref int i, string name)
        {
            if (i + 1 >= args.Length) throw new ArgumentException(name + " requires a value.");
            i++;
            return args[i];
        }

        /// <summary>
        /// 定位 data\commands.json。按优先级尝试：
        ///   1. exe 同目录下的 data\
        ///   2. exe 上一级目录下的 data\（安装包把 exe 放在 tools\ 子目录时用这条）
        ///   3. 从 exe 目录逐级向上找仓库根（开发时用）
        ///   4. 当前工作目录
        /// </summary>
        private static string FindDefaultCatalog()
        {
            try
            {
                string dir = Path.GetDirectoryName(typeof(Options).Assembly.Location) ?? Directory.GetCurrentDirectory();

                string sibling = Path.Combine(dir, "data", "commands.json");
                if (File.Exists(sibling)) return sibling;

                string parent = Path.Combine(Path.GetDirectoryName(dir) ?? dir, "data", "commands.json");
                if (File.Exists(parent)) return parent;

                DirectoryInfo d = new DirectoryInfo(dir);
                for (int depth = 0; d != null && depth < 8; depth++)
                {
                    string candidate = Path.Combine(d.FullName, "data", "commands.json");
                    if (File.Exists(candidate)) return candidate;
                    d = d.Parent;
                }
            }
            catch { }
            return Path.Combine(Directory.GetCurrentDirectory(), "data", "commands.json");
        }

        public static void PrintUsage()
        {
            Console.WriteLine(
@"PPT Shortcut Master - Command Scanner

Probes which idMso spellings are valid on THIS machine's PowerPoint build and
writes the result to verification.json, which the add-in merges over its
built-in catalog at startup.

Office exposes no public API to enumerate idMso values, so each catalog entry
carries several candidate spellings. GetEnabledMso throws for an unknown idMso,
which is what this tool uses as an existence test.

Usage:
  CommandScanner.exe [options]

Options:
  --launch            Start PowerPoint if it is not already running.
  --in <path>         Catalog to scan. Default: <repo>\data\commands.json
  --out <path>        Output file. Default: %AppData%\PPTShortcutMaster\Database\verification.json
  --report <path>     Also write a Markdown report to this path.
  --execute <ids>     Comma-separated command ids to ACTUALLY EXECUTE via
                      ExecuteMso. Only these become ""Verified""; everything else
                      that probes OK becomes ""Conditional"".
                      Do NOT pass many ids: commands like FileSaveAs or
                      TableInsertDialog open modal dialogs and will hang the scan.
  --sleep <ms>        Delay between commands (default 0).
  -v, --verbose       Print one line per command.
  -?, --help          Show this help.

Examples:
  CommandScanner.exe --launch --report tools\scan-report.md
  CommandScanner.exe --execute Copy,Paste,Undo,Redo,Bold,Italic

Result semantics:
  Conditional  idMso is valid on this Office build; execution not individually tested.
  Verified     idMso is valid AND ExecuteMso actually succeeded during this scan.
  Unsupported  no candidate idMso was recognised by this Office build.

After scanning, restart PowerPoint or click ""reload config"" on the add-in's ribbon tab.");
        }
    }
}
