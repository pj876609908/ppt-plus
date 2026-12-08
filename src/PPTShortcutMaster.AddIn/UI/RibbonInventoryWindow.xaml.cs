using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Windows;
using Microsoft.Win32;
using PPTShortcutMaster.Core.Logging;
using PPTShortcutMaster.Office.External;

namespace PPTShortcutMaster.AddIn.UI
{
    /// <summary>静态 Ribbon 清单的一行。</summary>
    public sealed class RibbonControlRow
    {
        public string AddIn { get; set; }
        public string Tab { get; set; }
        public string Group { get; set; }
        public string ControlId { get; set; }
        public string ControlType { get; set; }
        public string Label { get; set; }
        public string OnAction { get; set; }
        public string Path { get; set; }
        public string Role { get; set; }
        public string Description { get; set; }
    }

    /// <summary>
    /// 插件 Ribbon 静态清单（2.0.1）。
    /// 从本机加载项 DLL 的 customUI XML 中列出控件，用于回答“这个插件到底有哪些按钮/控件 ID”。
    /// 不执行任何插件代码，也不把 onAction 当作可调用命令。
    /// </summary>
    public partial class RibbonInventoryWindow : Window
    {
        private const string LogSource = "UI/RibbonInventory";
        private RibbonInventoryResult _result;

        public RibbonInventoryWindow()
        {
            InitializeComponent();
            Loaded += delegate { Scan(); };
        }

        private void Scan()
        {
            try
            {
                TxtSummary.Text = "正在扫描本机加载项 DLL…";
                TxtStatus.Text = "—";
                _result = RibbonXmlScanner.Scan();

                List<RibbonControlRow> rows = new List<RibbonControlRow>();
                foreach (RibbonControlInfo c in _result.Controls)
                {
                    RibbonControlRow row = new RibbonControlRow();
                    row.AddIn = c.AddInName;
                    row.Tab = c.TabLabel;
                    row.Group = c.GroupLabel;
                    row.ControlId = c.ControlId;
                    row.ControlType = c.ControlType;
                    row.Label = c.Label;
                    row.OnAction = c.OnAction;
                    row.Path = c.Path;
                    row.Role = c.Role;
                    row.Description = c.Description;
                    rows.Add(row);
                }
                ControlList.ItemsSource = rows;

                int dynamicLabels = 0;
                foreach (RibbonControlInfo c in _result.Controls) if (c.IsDynamicLabel) dynamicLabels++;

                TxtSummary.Text = string.Format(
                    "插件 {0} 个 / 控件 {1} 条（动态标签 {2} 条） / 错误 {3} 条",
                    _result.AddIns.Count, _result.Controls.Count, dynamicLabels, _result.Errors.Count);

                StringBuilder status = new StringBuilder();
                status.AppendLine("加载项：");
                foreach (RibbonAddInInfo info in _result.AddIns)
                    status.AppendLine("  " + info.ProgId + " — " + (info.Status ?? "—"));
                if (_result.Errors.Count > 0)
                {
                    status.AppendLine("错误：");
                    for (int i = 0; i < _result.Errors.Count && i < 8; i++)
                        status.AppendLine("  " + _result.Errors[i]);
                }
                TxtStatus.Text = status.ToString().TrimEnd();

                LogService.Instance.Info(LogSource,
                    "静态 Ribbon 扫描完成：" + TxtSummary.Text);
            }
            catch (Exception ex)
            {
                TxtSummary.Text = "扫描失败";
                TxtStatus.Text = ex.Message;
                LogService.Instance.Error(LogSource, "静态 Ribbon 扫描失败", ex);
            }
        }

        private void BtnRescan_Click(object sender, RoutedEventArgs e)
        {
            Scan();
        }

        private void BtnExport_Click(object sender, RoutedEventArgs e)
        {
            if (_result == null)
            {
                MessageBox.Show(this, "还没有扫描结果。", "导出", MessageBoxButton.OK, MessageBoxImage.Information);
                return;
            }
            SaveFileDialog dlg = new SaveFileDialog();
            dlg.Filter = "JSON 文件 (*.json)|*.json|所有文件 (*.*)|*.*";
            dlg.FileName = "ribbon-inventory.json";
            if (dlg.ShowDialog(this) != true) return;

            try
            {
                string json = RibbonXmlScanner.ToJson(_result);
                File.WriteAllText(dlg.FileName, json, new UTF8Encoding(false));
                TxtStatus.Text = "已导出：" + dlg.FileName;
            }
            catch (Exception ex)
            {
                MessageBox.Show(this, "导出失败：" + ex.Message, "导出", MessageBoxButton.OK, MessageBoxImage.Warning);
            }
        }

        private void BtnClose_Click(object sender, RoutedEventArgs e)
        {
            Close();
        }
    }
}
