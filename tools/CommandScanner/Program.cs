using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Text;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Json;

namespace PPTShortcutMaster.Tools.CommandScanner
{
    /// <summary>单个 idMso 候选的探测结果。</summary>
    internal sealed class ProbeResult
    {
        public string IdMso;
        public bool Exists;          // GetEnabledMso 没有抛异常 => 该 idMso 被本机 Office 识别
        public bool Enabled;         // 探测时的上下文下是否可用
        public string Error;         // 不存在时的异常消息
    }

    /// <summary>
    /// 命令扫描工具（规划 §5.3）。
    ///
    /// 为什么必须有这个工具：Office 没有提供枚举 idMso 的公开 API，
    /// 命令库里每条 Mso 命令都带若干候选拼写。只有在本机真实的 PowerPoint 上
    /// 逐条调用 CommandBars.GetEnabledMso 才能判定哪个拼写有效——
    /// GetEnabledMso 对未知 idMso 会抛 COMException，这正好可用作存在性判据。
    ///
    /// 分级说明（对规划 §5.2 的严格区分）：
    ///   * 默认只做探测，不执行命令。探测通过 = idMso 有效，标记为 Conditional，
    ///     并在 failureReason 字段里写明「执行行为未逐条实测」。
    ///   * 只有 --execute 明确列出的命令才会真正调用 ExecuteMso，成功后才标 Verified。
    ///   * 所有候选都无效的命令标 Unsupported。
    /// 这样不会把「没测过」谎报成「已验证」。
    ///
    /// --execute 之所以要求显式列出命令，是因为很多原生命令会弹出模态对话框
    /// （另存为、插入表格、背景格式…），批量执行会把扫描器和 PowerPoint 一起卡死。
    /// </summary>
    internal static class Program
    {
        private const int DefaultSleepBetweenMs = 0;

        [STAThread]
        private static int Main(string[] args)
        {
            Options opt;
            try
            {
                opt = Options.Parse(args);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine();
                Options.PrintUsage();
                return 2;
            }

            if (opt.ShowHelp)
            {
                Options.PrintUsage();
                return 0;
            }

            Console.OutputEncoding = new UTF8Encoding(false);

            try
            {
                return Run(opt);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("扫描失败：" + ex.Message);
                Console.Error.WriteLine(ex);
                return 1;
            }
        }

        private static int Run(Options opt)
        {
            // ---- 读取命令库 ----
            string catalogPath = opt.CatalogPath;
            if (!File.Exists(catalogPath))
            {
                Console.Error.WriteLine("找不到命令库文件：" + catalogPath);
                Console.Error.WriteLine("请先运行 tools\\gen-commands.ps1 生成 data\\commands.json。");
                return 2;
            }

            JsonValue catalogRoot;
            string parseError;
            if (!JsonParser.TryParse(File.ReadAllText(catalogPath, Encoding.UTF8), out catalogRoot, out parseError))
            {
                Console.Error.WriteLine("命令库解析失败：" + parseError);
                return 2;
            }

            CommandRegistry registry = new CommandRegistry();
            registry.Load(catalogRoot);

            List<CommandDefinition> targets = new List<CommandDefinition>();
            foreach (CommandDefinition c in registry.All)
            {
                if (c.ExecutionType != ExecutionType.Mso) continue;
                List<string> candidates = ReadCandidates(c, catalogRoot);
                if (candidates.Count == 0) continue;
                targets.Add(c);
            }

            Console.WriteLine(string.Format(CultureInfo.InvariantCulture,
                "命令库：{0} 条，其中待探测的原生命令 {1} 条。", registry.Count, targets.Count));

            // ---- 连接 PowerPoint ----
            object app = ConnectPowerPoint(opt.Launch);
            if (app == null) return 3;

            string officeVersion = SafeString(delegate { return ((dynamic)app).Version; }, "unknown");
            string officeBuild = SafeString(delegate { return ((dynamic)app).Build; }, "unknown");
            Console.WriteLine(string.Format(CultureInfo.InvariantCulture,
                "已连接 PowerPoint {0}（build {1}）。", officeVersion, officeBuild));
            Console.WriteLine();

            HashSet<string> executeSet = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
            foreach (string id in opt.ExecuteIds) executeSet.Add(id);

            // ---- 探测 ----
            JsonArray results = new JsonArray();
            int valid = 0, invalid = 0, enabledCount = 0, executed = 0, execOk = 0;
            StringBuilder report = new StringBuilder();
            report.AppendLine("# 命令扫描报告");
            report.AppendLine();
            report.AppendLine(string.Format(CultureInfo.InvariantCulture,
                "- 扫描时间：{0}", DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss", CultureInfo.InvariantCulture)));
            report.AppendLine(string.Format(CultureInfo.InvariantCulture,
                "- PowerPoint：{0} (build {1})", officeVersion, officeBuild));
            report.AppendLine(string.Format(CultureInfo.InvariantCulture, "- 待探测原生命令：{0}", targets.Count));
            report.AppendLine();
            report.AppendLine("| 命令 ID | 中文名 | 采用的 idMso | idMso 有效 | 当前可用 | 状态 |");
            report.AppendLine("| :--- | :--- | :--- | :--- | :--- | :--- |");

            int index = 0;
            foreach (CommandDefinition cmd in targets)
            {
                index++;
                List<string> candidates = ReadCandidates(cmd, catalogRoot);

                ProbeResult hit = null;
                foreach (string cand in candidates)
                {
                    ProbeResult r = ProbeIdMso(app, cand);
                    if (r.Exists) { hit = r; break; }
                }

                JsonObject row = new JsonObject();
                row.Set("id", cmd.Id);

                string availability;
                string note;
                string chosen = null;

                if (hit == null)
                {
                    availability = "Unsupported";
                    note = "所有候选 idMso 在 PowerPoint " + officeVersion + " 上均无效：" +
                           string.Join(", ", candidates.ToArray());
                    invalid++;
                }
                else
                {
                    chosen = hit.IdMso;
                    valid++;
                    if (hit.Enabled) enabledCount++;

                    if (executeSet.Contains(cmd.Id))
                    {
                        // 显式要求执行验证
                        string execError;
                        bool ok = TryExecuteMso(app, chosen, out execError);
                        executed++;
                        if (ok)
                        {
                            execOk++;
                            availability = "Verified";
                            note = "已在 PowerPoint " + officeVersion + " 实际执行成功。";
                        }
                        else
                        {
                            availability = "Conditional";
                            note = "idMso 有效但执行失败：" + execError;
                        }
                    }
                    else
                    {
                        availability = "Conditional";
                        note = hit.Enabled
                            ? "idMso 在 PowerPoint " + officeVersion + " 探测有效且当前可用；执行行为未逐条实测。"
                            : "idMso 在 PowerPoint " + officeVersion + " 探测有效，但探测时上下文不可用（需特定选择/视图）。执行行为未实测。";
                    }

                    row.Set("commandId", chosen);
                }

                row.Set("availability", availability);
                row.Set("verifiedOnVersion", CommandCatalogFormat.FormatOfficeVersion(officeVersion));
                row.Set("verifiedOnDate", DateTime.Now.ToString("yyyy-MM-dd", CultureInfo.InvariantCulture));
                row.Set("failureReason", note);
                results.Add(row);

                report.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    "| {0} | {1} | {2} | {3} | {4} | {5} |",
                    cmd.Id, cmd.Name, chosen ?? "—",
                    hit == null ? "否" : "是",
                    hit == null ? "—" : (hit.Enabled ? "是" : "否"),
                    availability));

                if (opt.Verbose)
                {
                    Console.WriteLine(string.Format(CultureInfo.InvariantCulture,
                        "[{0}/{1}] {2,-34} {3,-10} {4}",
                        index, targets.Count, cmd.Id, availability, chosen ?? "(无有效候选)"));
                }
                else if (index % 25 == 0)
                {
                    Console.Write(".");
                }

                if (opt.SleepBetweenMs > 0) System.Threading.Thread.Sleep(opt.SleepBetweenMs);
            }
            if (!opt.Verbose) Console.WriteLine();

            // ---- 写出 verification.json ----
            JsonObject root = new JsonObject();
            root.Set("_comment", "由 tools/CommandScanner 生成。启动时被 CommandRegistry 合并到内置命令库之上，" +
                                 "用于把 idMso 探测结果落到本机实际的 Office 版本。请勿手工编辑。");
            root.Set("version", CommandCatalogFormat.CurrentVersion);
            root.Set("generatedAtUtc", DateTime.UtcNow.ToString("o"));
            root.Set("officeVersion", officeVersion);
            root.Set("officeBuild", officeBuild);
            root.Set("mode", executed > 0 ? "probe+execute" : "probe-only");
            root.Set("commands", results);

            string outPath = opt.OutputPath;
            Directory.CreateDirectory(Path.GetDirectoryName(outPath));
            File.WriteAllText(outPath, JsonWriter.Write(root, true), new UTF8Encoding(false));

            if (!string.IsNullOrEmpty(opt.ReportPath))
            {
                report.AppendLine();
                report.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    "## 汇总\n\n- idMso 有效：{0}\n- 全部候选无效：{1}\n- 探测时可用：{2}\n- 实际执行验证：{3}（成功 {4}）",
                    valid, invalid, enabledCount, executed, execOk));
                File.WriteAllText(opt.ReportPath, report.ToString(), new UTF8Encoding(false));
            }

            Console.WriteLine();
            Console.WriteLine("扫描完成：");
            Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "  idMso 有效    : {0}", valid));
            Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "  全部候选无效  : {0}", invalid));
            Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "  探测时可用    : {0}", enabledCount));
            Console.WriteLine(string.Format(CultureInfo.InvariantCulture, "  实际执行验证  : {0}（成功 {1}）", executed, execOk));
            Console.WriteLine();
            Console.WriteLine("结果已写入：" + outPath);
            if (!string.IsNullOrEmpty(opt.ReportPath)) Console.WriteLine("报告已写入：" + opt.ReportPath);
            Console.WriteLine();
            Console.WriteLine("重启 PowerPoint（或点击功能区「重载配置」）后生效。");

            if (executed == 0 && valid > 0)
            {
                Console.WriteLine();
                Console.WriteLine("提示：本次为只读探测，标记为 Conditional 的命令表示 idMso 有效但未实测执行。");
                Console.WriteLine("      要把特定命令提升为 Verified，用 --execute 指定，例如：");
                Console.WriteLine("        CommandScanner.exe --execute Copy,Paste,Bold,Italic");
                Console.WriteLine("      不要批量执行——很多原生命令会弹模态对话框，会卡住扫描。");
            }

            return 0;
        }

        // ---------------- PowerPoint 连接 ----------------

        private static object ConnectPowerPoint(bool allowLaunch)
        {
            try
            {
                object app = Marshal.GetActiveObject("PowerPoint.Application");
                Console.WriteLine("已附加到正在运行的 PowerPoint。");
                return app;
            }
            catch (COMException)
            {
            }
            catch (Exception ex)
            {
                Console.WriteLine("附加运行中的 PowerPoint 失败：" + ex.Message);
            }

            if (!allowLaunch)
            {
                Console.Error.WriteLine();
                Console.Error.WriteLine("PowerPoint 未在运行。请先启动 PowerPoint，或使用 --launch 让扫描工具启动一个实例。");
                return null;
            }

            try
            {
                Console.WriteLine("正在启动 PowerPoint…");
                Type t = Type.GetTypeFromProgID("PowerPoint.Application");
                if (t == null)
                {
                    Console.Error.WriteLine("找不到 PowerPoint.Application ProgID。");
                    return null;
                }
                object app = Activator.CreateInstance(t);
                try { ((dynamic)app).Visible = -1; } catch { }
                return app;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("启动 PowerPoint 失败：" + ex.Message);
                return null;
            }
        }

        // ---------------- 探测 / 执行 ----------------

        private static ProbeResult ProbeIdMso(object app, string idMso)
        {
            ProbeResult r = new ProbeResult { IdMso = idMso };
            try
            {
                dynamic cb = ((dynamic)app).CommandBars;
                object enabled = cb.GetEnabledMso(idMso);
                r.Exists = true;
                r.Enabled = Convert.ToBoolean(enabled, CultureInfo.InvariantCulture);
            }
            catch (Exception ex)
            {
                r.Exists = false;
                r.Error = ex.Message;
            }
            return r;
        }

        private static bool TryExecuteMso(object app, string idMso, out string error)
        {
            error = null;
            try
            {
                dynamic cb = ((dynamic)app).CommandBars;
                cb.ExecuteMso(idMso);
                return true;
            }
            catch (Exception ex)
            {
                error = ex.Message;
                return false;
            }
        }

        // ---------------- 命令库读取 ----------------

        /// <summary>读取候选 idMso 列表；缺失时退回单条 commandId。</summary>
        private static List<string> ReadCandidates(CommandDefinition cmd, JsonValue catalogRoot)
        {
            List<string> list = new List<string>();
            JsonArray arr = FindCommandObject(cmd.Id, catalogRoot);
            if (arr != null)
            {
                foreach (JsonValue v in arr)
                {
                    JsonString s = v as JsonString;
                    if (s != null && !string.IsNullOrWhiteSpace(s.Value)) list.Add(s.Value.Trim());
                }
            }
            if (list.Count == 0 && !string.IsNullOrWhiteSpace(cmd.IdMso)) list.Add(cmd.IdMso.Trim());
            return list;
        }

        private static JsonArray FindCommandObject(string id, JsonValue catalogRoot)
        {
            JsonObject rootObj = catalogRoot as JsonObject;
            if (rootObj == null) return null;
            JsonArray commands = rootObj.GetArray("commands");
            if (commands == null) return null;

            foreach (JsonValue item in commands)
            {
                JsonObject o = item as JsonObject;
                if (o == null) continue;
                if (string.Equals(o.GetString("id", null), id, StringComparison.OrdinalIgnoreCase))
                    return o.GetArray("idMsoCandidates");
            }
            return null;
        }

        private static string SafeString(Func<object> getter, string fallback)
        {
            try
            {
                object v = getter();
                return v != null ? Convert.ToString(v, CultureInfo.InvariantCulture) : fallback;
            }
            catch { return fallback; }
        }
    }
}
