using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Text;
using System.Windows;
using System.Windows.Controls;
using Microsoft.Win32;
using PPTShortcutMaster.Core;
using PPTShortcutMaster.Core.Commands;
using PPTShortcutMaster.Core.Config;
using PPTShortcutMaster.Core.Conflicts;
using PPTShortcutMaster.Core.Context;
using PPTShortcutMaster.Core.Keyboard;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Core.Shortcuts;

namespace PPTShortcutMaster.AddIn.UI
{
    public enum MainWindowTab
    {
        Commands = 0,
        Profiles = 1,
        Log = 2,
        Cheatsheet = 3,
        Diagnostics = 4
    }

    /// <summary>
    /// 命令列表的一行。列表以命令为中心，绑定信息一并显示。
    /// 注意：WPF 数据绑定只识别属性，不识别字段，因此这些必须是属性。
    /// </summary>
    public sealed class CommandRow
    {
        public CommandDefinition Command { get; set; }
        public ShortcutBinding Binding { get; set; }
        public string KeyText { get; set; }
        public string DisplayName { get; set; }
        public string CategoryName { get; set; }
        public string StatusText { get; set; }
        public string EnabledText { get; set; }
        /// <summary>命令当前不可绑定（未验证 / 不支持），界面可据此淡化显示。</summary>
        public bool Dimmed { get; set; }
    }

    public sealed class CheatsheetRow
    {
        public string Key { get; set; }
        public string Description { get; set; }
        public string Status { get; set; }
    }

    /// <summary>
    /// 快捷键设置主窗口（规划 §4.3、§4.4）。
    /// 采用代码后置而非 MVVM 框架：本插件不引入任何第三方依赖，
    /// 且窗口运行在 PowerPoint 进程内，越少的基础设施越不容易出问题。
    /// </summary>
    public partial class MainWindow : Window
    {
        private const string LogSource = "UI";
        private const string AllCategoryToken = "*";
        private const string BoundCategoryToken = "*bound";

        private readonly ApplicationCore _core;
        private readonly ShortcutDispatcher _dispatcher;
        private readonly List<CommandRow> _rows = new List<CommandRow>();

        private CommandRow _selected;
        private string _category = AllCategoryToken;
        private bool _suppressEvents;
        private bool _logHooked;

        public MainWindow(ApplicationCore core, ShortcutDispatcher dispatcher)
        {
            InitializeComponent();
            _core = core;
            _dispatcher = dispatcher;

            Closed += MainWindow_Closed;
            Loaded += delegate
            {
                LoadCategories();
                LoadProfiles();
                RefreshCommandList();
                RefreshCheatsheet();
                RefreshLogView();
                RefreshDiagnostics();
                UpdateStatus();
                HookLog();
                TxtLogPath.Text = LogService.CurrentFilePath;
            };
        }

        public void SelectTab(MainWindowTab tab)
        {
            switch (tab)
            {
                case MainWindowTab.Commands: Tabs.SelectedItem = TabCommands; break;
                case MainWindowTab.Profiles: Tabs.SelectedItem = TabProfiles; break;
                case MainWindowTab.Log: Tabs.SelectedItem = TabLog; RefreshLogView(); break;
                case MainWindowTab.Cheatsheet: Tabs.SelectedItem = TabCheatsheet; RefreshCheatsheet(); break;
                case MainWindowTab.Diagnostics: Tabs.SelectedItem = TabDiag; RefreshDiagnostics(); break;
            }
        }

        // ================= 分类导航 =================

        private void LoadCategories()
        {
            _suppressEvents = true;
            try
            {
                CategoryList.Items.Clear();
                CategoryList.Items.Add(new ListBoxItem { Content = "全部命令", Tag = AllCategoryToken });
                CategoryList.Items.Add(new ListBoxItem { Content = "★ 已绑定", Tag = BoundCategoryToken });

                foreach (string cat in _core.Commands.GetCategories())
                {
                    CategoryList.Items.Add(new ListBoxItem
                    {
                        Content = CommandCategories.GetDisplayName(cat),
                        Tag = cat
                    });
                }
                CategoryList.SelectedIndex = 0;
            }
            finally { _suppressEvents = false; }
        }

        private void CategoryList_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_suppressEvents) return;
            ListBoxItem item = CategoryList.SelectedItem as ListBoxItem;
            _category = item != null && item.Tag != null ? item.Tag.ToString() : AllCategoryToken;
            RefreshCommandList();
        }

        // ================= 命令 / 映射列表 =================

        private void RefreshCommandList()
        {
            string previousSelectedId = _selected != null && _selected.Command != null ? _selected.Command.Id : null;
            string query = TxtSearch.Text != null ? TxtSearch.Text.Trim() : string.Empty;
            bool boundOnly = _category == BoundCategoryToken && query.Length == 0;

            _suppressEvents = true;
            try
            {
                _rows.Clear();
                CommandList.Items.Clear();

                // 候选命令集合：有搜索词时走搜索引擎，否则按分类过滤
                IEnumerable<CommandDefinition> source;
                if (query.Length > 0)
                {
                    List<CommandDefinition> found = new List<CommandDefinition>();
                    foreach (CommandSearchHit hit in _core.Commands.Search(query, 400)) found.Add(hit.Command);
                    source = found;
                }
                else if (_category == AllCategoryToken || boundOnly)
                {
                    source = _core.Commands.All;
                }
                else
                {
                    source = _core.Commands.ByCategory(_category);
                }

                foreach (CommandDefinition c in source)
                {
                    CommandRow row = BuildRow(c);
                    if (boundOnly && row.Binding == null) continue;
                    _rows.Add(row);
                    CommandList.Items.Add(row);
                }

                if (previousSelectedId != null)
                {
                    for (int i = 0; i < _rows.Count; i++)
                    {
                        if (_rows[i].Command != null && _rows[i].Command.Id == previousSelectedId)
                        {
                            CommandList.SelectedIndex = i;
                            break;
                        }
                    }
                }
            }
            finally { _suppressEvents = false; }

            if (CommandList.SelectedItem == null)
            {
                _selected = null;
                ClearPropertyPanel();
            }
            UpdateStatus();
        }

        private CommandRow BuildRow(CommandDefinition c)
        {
            ShortcutBinding b = FindBinding(c.Id);
            CommandRow row = new CommandRow();
            row.Command = c;
            row.Binding = b;
            row.DisplayName = c.Name;
            row.CategoryName = CommandCategories.GetDisplayName(c.Category);
            row.StatusText = AvailabilityText(c.Availability);
            row.EnabledText = b == null ? string.Empty : (b.Enabled ? "是" : "否");
            row.KeyText = b != null ? b.Key : "未绑定";
            row.Dimmed = !c.IsBindableByDefault;
            return row;
        }

        private ShortcutBinding FindBinding(string commandId)
        {
            if (_core.ActiveProfile == null || string.IsNullOrEmpty(commandId)) return null;
            foreach (ShortcutBinding b in _core.ActiveProfile.Shortcuts)
            {
                if (b != null && string.Equals(b.CommandId, commandId, StringComparison.OrdinalIgnoreCase))
                    return b;
            }
            return null;
        }

        private static string AvailabilityText(Availability a)
        {
            switch (a)
            {
                case Availability.Verified: return "已验证";
                case Availability.Conditional: return "条件可用";
                case Availability.Unverified: return "未验证";
                case Availability.Unsupported: return "不支持";
                default: return a.ToString();
            }
        }

        private void CommandList_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_suppressEvents) return;
            _selected = CommandList.SelectedItem as CommandRow;
            ShowProperties();
        }

        private void CommandList_MouseDoubleClick(object sender, System.Windows.Input.MouseButtonEventArgs e)
        {
            CommandRow row = CommandList.SelectedItem as CommandRow;
            if (row != null) CaptureBox.BeginCapture();
        }

        private void TxtSearch_TextChanged(object sender, TextChangedEventArgs e)
        {
            RefreshCommandList();
        }

        // ================= 属性面板 =================

        private void ClearPropertyPanel()
        {
            _suppressEvents = true;
            try
            {
                TxtCmdName.Text = "—";
                TxtCmdIdLine.Text = "—";
                TxtCmdExec.Text = "—";
                TxtCmdStatus.Text = "—";
                TxtCmdContext.Text = "—";
                TxtCmdDesc.Text = "—";
                CaptureBox.Chord = KeyChord.Empty;
                ChkEnabled.IsChecked = true;
                ChkOverrideBuiltIn.IsChecked = false;
                ChkAllowUnverified.IsChecked = false;
                TxtConflicts.Text = "选择左侧列表中的一个命令后可编辑绑定。";
                TxtConflicts.Foreground = System.Windows.Media.Brushes.Gray;
            }
            finally { _suppressEvents = false; }
        }

        private void ShowProperties()
        {
            if (_selected == null || _selected.Command == null) { ClearPropertyPanel(); return; }

            CommandDefinition c = _selected.Command;
            ShortcutBinding b = _selected.Binding;

            _suppressEvents = true;
            try
            {
                TxtCmdName.Text = c.Name + (string.IsNullOrEmpty(c.NameEn) ? string.Empty : "  (" + c.NameEn + ")");
                TxtCmdIdLine.Text = c.Id;
                TxtCmdExec.Text = c.ExecutionType + (string.IsNullOrEmpty(c.IdMso) ? string.Empty : "  /  idMso: " + c.IdMso);

                StringBuilder status = new StringBuilder(AvailabilityText(c.Availability));
                if (!string.IsNullOrEmpty(c.VerifiedOnVersion))
                    status.Append("　验证于 ").Append(c.VerifiedOnVersion);
                if (!string.IsNullOrEmpty(c.FailureReason))
                    status.Append("　原因：").Append(c.FailureReason);
                TxtCmdStatus.Text = status.ToString();

                List<string> ctxNames = ContextMaskExtensions.ToNames(c.AllowedContexts);
                TxtCmdContext.Text = ctxNames.Count == 0 ? "任意" : string.Join(", ", ctxNames.ToArray());
                if (c.MinShapeCount > 1)
                    TxtCmdContext.Text += string.Format(CultureInfo.InvariantCulture,
                        "（至少选中 {0} 个对象）", c.MinShapeCount);

                TxtCmdDesc.Text = string.IsNullOrEmpty(c.Description)
                    ? string.IsNullOrEmpty(c.Keywords) ? "—" : "关键词：" + c.Keywords
                    : c.Description;

                CaptureBox.Chord = b != null ? b.Chord : KeyChord.Empty;
                ChkEnabled.IsChecked = b == null || b.Enabled;
                ChkOverrideBuiltIn.IsChecked = b != null && b.OverrideBuiltIn;
                ChkAllowUnverified.IsChecked = b != null && b.AllowUnverified;
            }
            finally { _suppressEvents = false; }

            RunConflictCheck();
        }

        private void RunConflictCheck()
        {
            if (_selected == null || _selected.Command == null) return;

            KeyChord chord = CaptureBox.Chord;
            if (!chord.IsValid)
            {
                TxtConflicts.Foreground = System.Windows.Media.Brushes.Gray;
                TxtConflicts.Text = "尚未录入快捷键。点击上方录入框后按下组合键。";
                return;
            }

            ShortcutBinding candidate = new ShortcutBinding();
            candidate.Id = _selected.Binding != null ? _selected.Binding.Id : Guid.NewGuid().ToString("N").Substring(0, 8);
            candidate.Chord = chord;
            candidate.Key = chord.ToDisplayString();
            candidate.CommandId = _selected.Command.Id;
            candidate.OverrideBuiltIn = ChkOverrideBuiltIn.IsChecked == true;
            candidate.AllowUnverified = ChkAllowUnverified.IsChecked == true;

            List<ConflictInfo> conflicts;
            bool ok = _core.ValidateBinding(candidate, out conflicts);

            StringBuilder sb = new StringBuilder();
            bool hasWarning = false;
            foreach (ConflictInfo ci in conflicts)
            {
                if (ci.Severity == ConflictSeverity.Info) continue;
                sb.Append('[').Append(ci.Source).Append("] ").Append(ci.Message).Append('\n');
                if (ci.Severity == ConflictSeverity.Warning) hasWarning = true;
            }

            if (!_selected.Command.IsBindableByDefault && !candidate.AllowUnverified)
            {
                sb.Append("[命令状态] 该命令为 ").Append(AvailabilityText(_selected.Command.Availability))
                  .Append("，默认不允许绑定。请先运行命令扫描工具验证，或勾选「允许执行未验证命令」。\n");
                hasWarning = true;
            }

            if (sb.Length == 0) sb.Append("未发现冲突。");

            TxtConflicts.Text = sb.ToString().TrimEnd();
            TxtConflicts.Foreground = !ok
                ? System.Windows.Media.Brushes.Firebrick
                : (hasWarning ? new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0x8A, 0x5A, 0x00))
                              : new System.Windows.Media.SolidColorBrush(System.Windows.Media.Color.FromRgb(0x1B, 0x6B, 0x2A)));
        }

        private void CaptureBox_ChordCaptured(object sender, KeyChord chord)
        {
            RunConflictCheck();
            UpdateStatus();
        }

        private void CaptureBox_CaptureCancelled(object sender, EventArgs e)
        {
            RunConflictCheck();
        }

        private void CaptureBox_Cleared(object sender, EventArgs e)
        {
            RunConflictCheck();
        }

        private void BindingOption_Changed(object sender, RoutedEventArgs e)
        {
            if (_suppressEvents) return;
            RunConflictCheck();
        }

        // ================= 应用 / 移除 =================

        private void BtnApply_Click(object sender, RoutedEventArgs e)
        {
            if (_selected == null || _selected.Command == null)
            {
                Info("请先在列表中选择一个命令。");
                return;
            }

            CommandDefinition cmd = _selected.Command;
            KeyChord chord = CaptureBox.Chord;

            if (!chord.IsValid)
            {
                Info("请先录入快捷键。");
                return;
            }

            string bindReason;
            bool allowSingleKey = _core.Settings != null && _core.Settings.AllowSingleKeyShortcuts;
            if (!chord.IsBindable(allowSingleKey, out bindReason))
            {
                Error("无法绑定：" + bindReason);
                return;
            }

            bool allowUnverified = ChkAllowUnverified.IsChecked == true;
            if (!cmd.IsBindableByDefault && !allowUnverified)
            {
                Error("命令「" + cmd.Name + "」当前为 " + AvailabilityText(cmd.Availability) +
                      "，默认不允许绑定。\n\n请先用 tools\\CommandScanner 在你的 Office 版本上验证该命令，" +
                      "或勾选「允许执行未验证命令」后再试。");
                return;
            }

            ShortcutBinding existing = _selected.Binding;
            ShortcutBinding b = existing ?? new ShortcutBinding();
            b.Chord = chord;
            b.Key = chord.ToDisplayString();
            b.CommandId = cmd.Id;
            b.Enabled = ChkEnabled.IsChecked != false;
            b.OverrideBuiltIn = ChkOverrideBuiltIn.IsChecked == true;
            b.AllowUnverified = allowUnverified;

            List<ConflictInfo> conflicts;
            if (!_core.ValidateBinding(b, out conflicts))
            {
                StringBuilder sb = new StringBuilder("存在阻止保存的冲突：\n\n");
                foreach (ConflictInfo ci in conflicts)
                    if (ci.Severity == ConflictSeverity.Error) sb.Append("• ").Append(ci.Message).Append('\n');
                Error(sb.ToString());
                return;
            }

            if (ConflictDetector.HasWarning(conflicts) && !b.OverrideBuiltIn)
            {
                StringBuilder sb = new StringBuilder();
                foreach (ConflictInfo ci in conflicts)
                    if (ci.Severity == ConflictSeverity.Warning) sb.Append("• ").Append(ci.Message).Append('\n');
                MessageBoxResult r = MessageBox.Show(
                    sb.ToString() + "\n确定要绑定吗？",
                    "冲突确认", MessageBoxButton.YesNo, MessageBoxImage.Warning);
                if (r != MessageBoxResult.Yes) return;
            }

            if (existing == null) _core.AddBinding(b);
            _core.Save();

            LogService.Instance.Info(LogSource, string.Format(CultureInfo.InvariantCulture,
                "绑定已保存：{0} -> {1} ({2})", b.Key, cmd.Name, cmd.Id));

            RefreshCommandList();
            RefreshCheatsheet();
            UpdateStatus();
            Info("已保存并立即生效。");
        }

        private void BtnRemove_Click(object sender, RoutedEventArgs e)
        {
            if (_selected == null || _selected.Binding == null)
            {
                Info("该命令当前没有绑定。");
                return;
            }
            string bindingId = _selected.Binding.Id;
            string key = _selected.Binding.Key;
            if (_core.RemoveBinding(bindingId))
            {
                _core.Save();
                RefreshCommandList();
                RefreshCheatsheet();
                UpdateStatus();
                Info("已移除绑定 " + key + "。");
            }
        }

        // ================= 方案管理 =================

        private void LoadProfiles()
        {
            _suppressEvents = true;
            try
            {
                CmbProfiles.Items.Clear();
                ProfileList.Items.Clear();
                foreach (Profile p in _core.Profiles.Profiles)
                {
                    CmbProfiles.Items.Add(new ComboBoxItem { Content = p.Name, Tag = p.Id });
                    ProfileList.Items.Add(new ListBoxItem
                    {
                        Content = p.Name + (p.Id == _core.ActiveProfile.Id ? "　（当前）" : string.Empty),
                        Tag = p.Id
                    });
                }
                SelectComboById(CmbProfiles, _core.ActiveProfile.Id);
                SelectListById(ProfileList, _core.ActiveProfile.Id);
                ShowProfileInfo();
            }
            finally { _suppressEvents = false; }
        }

        private static void SelectComboById(ComboBox cmb, string id)
        {
            for (int i = 0; i < cmb.Items.Count; i++)
            {
                ComboBoxItem item = cmb.Items[i] as ComboBoxItem;
                if (item != null && Equals(item.Tag, id)) { cmb.SelectedIndex = i; return; }
            }
            if (cmb.Items.Count > 0) cmb.SelectedIndex = 0;
        }

        private static void SelectListById(ListBox list, string id)
        {
            for (int i = 0; i < list.Items.Count; i++)
            {
                ListBoxItem item = list.Items[i] as ListBoxItem;
                if (item != null && Equals(item.Tag, id)) { list.SelectedIndex = i; return; }
            }
            if (list.Items.Count > 0) list.SelectedIndex = 0;
        }

        private string SelectedProfileId()
        {
            ListBoxItem item = ProfileList.SelectedItem as ListBoxItem;
            if (item != null && item.Tag != null) return item.Tag.ToString();
            ComboBoxItem ci = CmbProfiles.SelectedItem as ComboBoxItem;
            if (ci != null && ci.Tag != null) return ci.Tag.ToString();
            return _core.ActiveProfile.Id;
        }

        private void ShowProfileInfo()
        {
            Profile p = _core.Profiles.Get(SelectedProfileId());
            if (p == null) { TxtProfileInfo.Text = "—"; return; }

            int enabled = 0;
            foreach (ShortcutBinding b in p.Shortcuts) if (b != null && b.Enabled) enabled++;

            TxtProfileInfo.Text = string.Format(CultureInfo.InvariantCulture,
                "名称：{0}\nID：{1}\n映射：{2} 条（启用 {3}）\n创建：{4}\n修改：{5}\n说明：{6}",
                p.Name, p.Id, p.Shortcuts.Count, enabled,
                p.CreatedAtUtc.ToLocalTime().ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture),
                p.UpdatedAtUtc.ToLocalTime().ToString("yyyy-MM-dd HH:mm", CultureInfo.InvariantCulture),
                string.IsNullOrEmpty(p.Description) ? "—" : p.Description);

            TxtProfileNotes.Text = p.Description ?? string.Empty;
        }

        private void ProfileList_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_suppressEvents) return;
            ShowProfileInfo();
        }

        private void CmbProfiles_SelectionChanged(object sender, SelectionChangedEventArgs e)
        {
            if (_suppressEvents) return;
            ComboBoxItem item = CmbProfiles.SelectedItem as ComboBoxItem;
            if (item == null || item.Tag == null) return;
            string id = item.Tag.ToString();
            if (id == _core.ActiveProfile.Id) return;

            if (_core.SetActiveProfile(id))
            {
                LoadProfiles();
                LoadCategories();
                RefreshCommandList();
                RefreshCheatsheet();
                UpdateStatus();
                Info("已切换方案。");
            }
        }

        private void BtnSetActiveProfile_Click(object sender, RoutedEventArgs e)
        {
            string id = SelectedProfileId();
            if (_core.SetActiveProfile(id))
            {
                LoadProfiles();
                LoadCategories();
                RefreshCommandList();
                RefreshCheatsheet();
                UpdateStatus();
                Info("已切换方案。");
            }
        }

        private void BtnNewProfile_Click(object sender, RoutedEventArgs e)
        {
            string name = Prompt("新建方案", "请输入方案名称：", "新方案");
            if (string.IsNullOrEmpty(name)) return;
            _core.CreateProfile(name);
            _core.Save();
            LoadProfiles();
            UpdateStatus();
        }

        private void BtnCopyProfile_Click(object sender, RoutedEventArgs e)
        {
            string id = SelectedProfileId();
            string name = Prompt("复制方案", "新方案名称：", null);
            if (string.IsNullOrEmpty(name)) return;
            if (_core.DuplicateProfile(id, name) == null) { Error("复制失败：未找到源方案。"); return; }
            _core.Save();
            LoadProfiles();
            UpdateStatus();
        }

        private void BtnDeleteProfile_Click(object sender, RoutedEventArgs e)
        {
            string id = SelectedProfileId();
            Profile p = _core.Profiles.Get(id);
            if (p == null) return;
            if (MessageBox.Show("确定删除方案「" + p.Name + "」？\n（删除前会自动备份到 Backup 目录）",
                    "删除确认", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes) return;

            if (!_core.DeleteProfile(id))
            {
                Error("无法删除：至少要保留一个方案。");
                return;
            }
            LoadProfiles();
            LoadCategories();
            RefreshCommandList();
            UpdateStatus();
        }

        private void BtnRenameProfile_Click(object sender, RoutedEventArgs e)
        {
            Profile p = _core.Profiles.Get(SelectedProfileId());
            if (p == null) return;
            string name = Prompt("重命名方案", "新名称：", p.Name);
            if (string.IsNullOrEmpty(name)) return;
            p.Name = name;
            _core.Save();
            LoadProfiles();
        }

        private void BtnSaveProfileNotes_Click(object sender, RoutedEventArgs e)
        {
            Profile p = _core.Profiles.Get(SelectedProfileId());
            if (p == null) return;
            p.Description = TxtProfileNotes.Text ?? string.Empty;
            _core.Save();
            ShowProfileInfo();
            Info("方案备注已保存。");
        }

        // ================= 导入导出 =================

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "PPT Shortcut Master 方案 (*.json)|*.json";
            dlg.FileName = "ppt-shortcuts-" + _core.ActiveProfile.Id + ".json";
            if (dlg.ShowDialog(this) != true) return;

            try
            {
                string json = _core.ExportActiveProfile();
                File.WriteAllText(dlg.FileName, json, new UTF8Encoding(false));
                Info("已导出到 " + dlg.FileName);
            }
            catch (Exception ex) { Error("导出失败：" + ex.Message); }
        }

        private void BtnImport_Click(object sender, RoutedEventArgs e)
        {
            OpenFileDialog dlg = new OpenFileDialog();
            dlg.Filter = "PPT Shortcut Master 方案 (*.json)|*.json|所有文件 (*.*)|*.*";
            if (dlg.ShowDialog(this) != true) return;

            try
            {
                string json = File.ReadAllText(dlg.FileName, Encoding.UTF8);
                string err;
                Profile p = _core.ImportProfile(json, out err);
                if (p == null) { Error("导入失败：" + err); return; }

                _core.Save();
                LoadProfiles();
                LoadCategories();
                RefreshCommandList();
                UpdateStatus();
                Info("已导入方案「" + p.Name + "」（ID: " + p.Id + "）。可在方案列表中切换。");
            }
            catch (Exception ex) { Error("导入失败：" + ex.Message); }
        }

        private void BtnRestoreDefaults_Click(object sender, RoutedEventArgs e)
        {
            if (MessageBox.Show("将恢复出厂默认配置。\n当前配置会先自动备份到 Backup 目录，确定继续？",
                    "恢复默认", MessageBoxButton.YesNo, MessageBoxImage.Warning) != MessageBoxResult.Yes) return;

            try
            {
                _core.RestoreDefaults();
                LoadProfiles();
                LoadCategories();
                RefreshCommandList();
                RefreshCheatsheet();
                UpdateStatus();
                Info("已恢复默认配置。");
            }
            catch (Exception ex) { Error("恢复默认失败：" + ex.Message); }
        }

        // ================= 暂停 =================

        private void BtnPause_Checked(object sender, RoutedEventArgs e)
        {
            if (_core == null || _suppressEvents) return;
            _core.SetPaused(true);
            UpdateStatus();
        }

        private void BtnPause_Unchecked(object sender, RoutedEventArgs e)
        {
            if (_core == null || _suppressEvents) return;
            _core.SetPaused(false);
            UpdateStatus();
        }

        // ================= 日志 =================

        private void HookLog()
        {
            if (_logHooked) return;
            _logHooked = true;
            LogService.Instance.EntryAdded += OnLogEntry;
        }

        private void OnLogEntry(object sender, LogEntry entry)
        {
            if (entry == null) return;
            try
            {
                Dispatcher.BeginInvoke((Action)(delegate
                {
                    if (!IsLoaded) return;
                    TxtLog.AppendText(entry.Format() + Environment.NewLine);
                    TxtLog.ScrollToEnd();
                }));
            }
            catch { }
        }

        private void RefreshLogView()
        {
            StringBuilder sb = new StringBuilder();
            foreach (LogEntry e in LogService.Instance.Recent(500))
                sb.Append(e.Format()).Append(Environment.NewLine);
            TxtLog.Text = sb.ToString();
            TxtLog.ScrollToEnd();
            TxtLogPath.Text = LogService.CurrentFilePath;
        }

        private void BtnRefreshLog_Click(object sender, RoutedEventArgs e) { RefreshLogView(); }
        private void BtnClearLogView_Click(object sender, RoutedEventArgs e) { TxtLog.Clear(); }

        private void BtnOpenLogDir_Click(object sender, RoutedEventArgs e)
        {
            try { AppPaths.EnsureDirectories(); Process.Start(AppPaths.LogsDir); }
            catch (Exception ex) { Error("打开日志目录失败：" + ex.Message); }
        }

        // ================= 速查表 =================

        private void RefreshCheatsheet()
        {
            List<CheatsheetRow> rows = new List<CheatsheetRow>();
            foreach (KeyValuePair<string, string> kv in BuiltInShortcuts.All())
            {
                string status = "原生可用";
                if (_core.ActiveProfile != null)
                {
                    foreach (ShortcutBinding b in _core.ActiveProfile.Shortcuts)
                    {
                        if (b == null || !b.Enabled || !b.HasValidChord) continue;
                        if (string.Equals(b.Chord.ToDisplayString(), kv.Key, StringComparison.OrdinalIgnoreCase))
                        {
                            CommandDefinition c = _core.Commands.Get(b.CommandId);
                            status = "冲突：已被本插件映射到「" + (c != null ? c.Name : b.CommandId) + "」";
                            break;
                        }
                    }
                }
                rows.Add(new CheatsheetRow { Key = kv.Key, Description = kv.Value, Status = status });
            }
            CheatsheetList.ItemsSource = rows;
        }

        // ================= 诊断 =================

        private void RefreshDiagnostics()
        {
            // 先把两个排障开关同步成 settings.json 里的真实值，
            // 否则用户手改过配置文件后界面会显示成相反状态
            if (_core != null && _core.Settings != null)
            {
                _suppressEvents = true;
                try
                {
                    ChkLogAllKeys.IsChecked = _core.Settings.LogAllKeyEvents;
                    ChkSingleKey.IsChecked = _core.Settings.AllowSingleKeyShortcuts;
                    ChkSwallowAltUp.IsChecked = _core.Settings.SwallowAltKeyUp;
                    SelectGraceOption(_core.Settings.ForegroundGraceMs);
                }
                finally { _suppressEvents = false; }
            }

            StringBuilder sb = new StringBuilder();
            sb.AppendLine("PPT Shortcut Master 诊断");
            sb.AppendLine("========================");
            sb.AppendLine("插件目录：" + AssemblyResolverPath());
            sb.AppendLine("配置目录：" + AppPaths.Root);
            sb.AppendLine("日志文件：" + LogService.CurrentFilePath);
            sb.AppendLine();
            if (_core != null)
            {
                sb.AppendLine(_core.GetStatusSummary());
                sb.AppendLine(string.Format(CultureInfo.InvariantCulture,
                    "命令库：Verified {0} / Conditional {1} / Unverified {2} / Unsupported {3}",
                    _core.Commands.CountByAvailability(Availability.Verified),
                    _core.Commands.CountByAvailability(Availability.Conditional),
                    _core.Commands.CountByAvailability(Availability.Unverified),
                    _core.Commands.CountByAvailability(Availability.Unsupported)));
                sb.AppendLine("内部重复映射：" + _core.DetectInternalConflicts().Count + " 组");
            }
            sb.AppendLine();
            if (_dispatcher != null) sb.AppendLine(_dispatcher.GetDiagnostics());
            else sb.AppendLine("调度器未启动。");

            TxtDiag.Text = sb.ToString();
        }

        private static string AssemblyResolverPath()
        {
            try
            {
                return Path.GetDirectoryName(typeof(MainWindow).Assembly.Location) ?? "(未知)";
            }
            catch { return "(未知)"; }
        }

        private void BtnRefreshDiag_Click(object sender, RoutedEventArgs e) { RefreshDiagnostics(); }

        private void BtnRefreshContext_Click(object sender, RoutedEventArgs e)
        {
            if (_dispatcher != null && _dispatcher.Tracker != null) _dispatcher.Tracker.RefreshNow();
            RefreshDiagnostics();
        }

        private void BtnWriteDiagLog_Click(object sender, RoutedEventArgs e)
        {
            LogService.Instance.Info(LogSource, "用户请求写入诊断信息：\r\n" + TxtDiag.Text);
            Info("诊断信息已写入日志。");
        }

        /// <summary>
        /// 把下拉框选到当前配置值。用户手改过 settings.json、值不在预设档位里时，
        /// 临时补一个「自定义」项，避免界面显示成一个和实际不符的档位。
        /// 调用方负责置 _suppressEvents，否则会反过来触发一次保存。
        /// </summary>
        private void SelectGraceOption(int ms)
        {
            string tag = ms.ToString(CultureInfo.InvariantCulture);
            int idx = -1;
            for (int i = 0; i < ComboForegroundGrace.Items.Count; i++)
            {
                ComboBoxItem it = ComboForegroundGrace.Items[i] as ComboBoxItem;
                if (it != null && string.Equals(Convert.ToString(it.Tag, CultureInfo.InvariantCulture),
                                                tag, StringComparison.Ordinal))
                {
                    idx = i;
                    break;
                }
            }

            if (idx < 0)
            {
                // 先清掉上一次刷新留下的自定义项，否则每刷新一次就多一项
                for (int i = ComboForegroundGrace.Items.Count - 1; i >= 0; i--)
                {
                    ComboBoxItem it = ComboForegroundGrace.Items[i] as ComboBoxItem;
                    if (it != null && it.Tag != null &&
                        Convert.ToString(it.Tag, CultureInfo.InvariantCulture) == "custom")
                        ComboForegroundGrace.Items.RemoveAt(i);
                }
                ComboBoxItem custom = new ComboBoxItem();
                custom.Content = "自定义（" + tag + " 毫秒）";
                custom.Tag = "custom";
                ComboForegroundGrace.Items.Add(custom);
                idx = ComboForegroundGrace.Items.Count - 1;
            }

            ComboForegroundGrace.SelectedIndex = idx;
        }

        private void ForegroundGrace_Changed(object sender, SelectionChangedEventArgs e)
        {
            if (_suppressEvents || _core == null || _core.Settings == null) return;
            ComboBoxItem it = ComboForegroundGrace.SelectedItem as ComboBoxItem;
            if (it == null || it.Tag == null) return;

            string tag = Convert.ToString(it.Tag, CultureInfo.InvariantCulture);
            int ms;
            if (!int.TryParse(tag, NumberStyles.Integer, CultureInfo.InvariantCulture, out ms)) return;

            SaveDiagSettings(delegate
            {
                _core.Settings.ForegroundGraceMs = ms;
                return "前台宽限期已设为 " + ms.ToString(CultureInfo.InvariantCulture) + " 毫秒。";
            });
        }

        /// <summary>
        /// 诊断页的开关：写回 settings.json 并立即生效，不需要重启 PowerPoint。
        /// </summary>
        private void DiagOption_Changed(object sender, RoutedEventArgs e)
        {
            if (_suppressEvents || _core == null || _core.Settings == null) return;
            SaveDiagSettings(delegate
            {
                _core.Settings.LogAllKeyEvents = ChkLogAllKeys.IsChecked == true;
                _core.Settings.AllowSingleKeyShortcuts = ChkSingleKey.IsChecked == true;
                _core.Settings.SwallowAltKeyUp = ChkSwallowAltUp.IsChecked == true;
                return string.Format(CultureInfo.InvariantCulture,
                    "排障选项已更新：逐键日志={0}，允许单键绑定={1}，吞 Alt 抬起={2}",
                    _core.Settings.LogAllKeyEvents,
                    _core.Settings.AllowSingleKeyShortcuts,
                    _core.Settings.SwallowAltKeyUp);
            });
        }

        /// <summary>
        /// 三个诊断开关的公共落盘路径：保存 → 立刻应用到运行时 → 记日志 → 刷新界面。
        /// 抽出来是为了避免每加一个开关就多一份「忘记 ApplySettings」的机会——
        /// 那种漏掉的后果是「界面显示已生效，实际没生效」，非常难查。
        /// </summary>
        private void SaveDiagSettings(Func<string> mutate)
        {
            try
            {
                string message = mutate();
                _core.Store.SaveSettings(_core.Settings);

                if (_dispatcher != null) _dispatcher.ApplySettings();

                LogService.Instance.Info(LogSource, message);

                // 关掉逐键日志时给一句提示，避免用户忘了它一直开着把日志刷爆
                if (_core.Settings.LogAllKeyEvents)
                    Info("已开启逐键日志。现在按一下快捷键，再去「运行日志」页看判定结果。排查完记得关掉。");
                else
                    Info(message + " 已保存并立即生效。");

                RefreshDiagnostics();
            }
            catch (Exception ex)
            {
                Error("保存排障选项失败：" + ex.Message);
            }
        }

        private void BtnOpenConfig_Click(object sender, RoutedEventArgs e)
        {
            try { AppPaths.EnsureDirectories(); Process.Start(AppPaths.Root); }
            catch (Exception ex) { Error("打开配置目录失败：" + ex.Message); }
        }

        // ================= 通用 =================

        private void UpdateStatus()
        {
            if (_core == null) return;
            // 常驻提醒：本窗口打开期间快捷键是被特意放行的（否则在录入框里按
            // Ctrl+Alt+L 会当场触发对齐命令，快捷键根本录不进去）。
            // 用户很容易开着这个窗口切回 PowerPoint 按快捷键，然后以为插件坏了。
            string text = "⚠ 本窗口打开期间快捷键不生效，关闭后再试　|　" + _core.GetStatusSummary();
            if (_dispatcher != null && !string.IsNullOrEmpty(_dispatcher.LastResultText))
                text += "　|　" + _dispatcher.LastResultText;
            TxtStatus.Text = text;

            // 同步暂停按钮状态；抑制事件避免刷新界面时反向触发 SetPaused
            _suppressEvents = true;
            try { BtnPause.IsChecked = _core.IsPaused; }
            finally { _suppressEvents = false; }
        }

        /// <summary>非打扰式提示：只写状态栏。频繁操作弹对话框会严重影响使用体验。</summary>
        private void Info(string message)
        {
            TxtStatus.Text = message;
        }

        private void Error(string message)
        {
            TxtStatus.Text = message;
            MessageBox.Show(this, message, "PPT Shortcut Master", MessageBoxButton.OK, MessageBoxImage.Warning);
        }

        /// <summary>
        /// 简易输入对话框。WPF 没有内置 InputBox，
        /// 这里用一个最小窗口实现，避免引入 WinForms 的 InputBox（它并不存在）或第三方库。
        /// </summary>
        private string Prompt(string title, string label, string defaultValue)
        {
            Window dlg = new Window();
            dlg.Title = title;
            dlg.Owner = this;
            dlg.Width = 380;
            dlg.SizeToContent = SizeToContent.Height;
            dlg.WindowStartupLocation = WindowStartupLocation.CenterOwner;
            dlg.ResizeMode = ResizeMode.NoResize;
            dlg.FontFamily = FontFamily;
            dlg.FontSize = FontSize;

            StackPanel panel = new StackPanel { Margin = new Thickness(14) };
            panel.Children.Add(new TextBlock { Text = label, Margin = new Thickness(0, 0, 0, 6) });
            TextBox input = new TextBox { Text = defaultValue ?? string.Empty };
            panel.Children.Add(input);

            StackPanel buttons = new StackPanel
            {
                Orientation = Orientation.Horizontal,
                HorizontalAlignment = HorizontalAlignment.Right,
                Margin = new Thickness(0, 14, 0, 0)
            };
            Button ok = new Button { Content = "确定", Width = 76, IsDefault = true };
            Button cancel = new Button { Content = "取消", Width = 76, IsCancel = true, Margin = new Thickness(8, 0, 0, 0) };
            buttons.Children.Add(ok);
            buttons.Children.Add(cancel);
            panel.Children.Add(buttons);

            dlg.Content = panel;
            string result = null;
            ok.Click += delegate
            {
                result = input.Text != null ? input.Text.Trim() : string.Empty;
                dlg.DialogResult = true;
            };
            input.Focus();
            input.SelectAll();

            bool? shown = dlg.ShowDialog();
            return shown == true ? result : null;
        }

        private void MainWindow_Closed(object sender, EventArgs e)
        {
            // 解除日志订阅，避免窗口关闭后仍被回调（会导致访问已释放的控件）
            if (_logHooked)
            {
                try { LogService.Instance.EntryAdded -= OnLogEntry; } catch { }
                _logHooked = false;
            }
            // 前台窗口登记由 Connect 在 Closed 事件中清理
        }
    }
}
