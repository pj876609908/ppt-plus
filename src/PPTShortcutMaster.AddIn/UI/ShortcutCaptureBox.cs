using System;
using System.Windows;
using System.Windows.Controls;
using System.Windows.Input;
using System.Windows.Media;
using PPTShortcutMaster.Core.Keyboard;

namespace PPTShortcutMaster.AddIn.UI
{
    /// <summary>
    /// 快捷键录入框（规划 §4.4）。
    ///
    /// 点击后进入捕获状态，识别修饰键与主键并输出规范化组合。
    /// 实现要点：
    /// - 用 PreviewKeyDown 而不是 KeyDown：TextBox 会先吃掉部分按键；
    /// - Alt 组合在 WPF 里表现为 Key.System，真实键在 e.SystemKey；
    /// - 只按修饰键时不结束捕获，继续等待主键；
    /// - Esc 取消，Backspace/Delete 清空；
    /// - 通过 KeyInterop.VirtualKeyFromKey 得到 Win32 虚拟键码，
    ///   与键盘钩子侧使用同一套编码，保证「录到的」就是「能匹配上的」。
    /// </summary>
    public sealed class ShortcutCaptureBox : TextBox
    {
        private static readonly Brush CaptureBrush = new SolidColorBrush(Color.FromRgb(0xFF, 0xF4, 0xCE));
        private static readonly Brush NormalBrush = SystemColors.WindowBrush;

        private KeyChord _chord;

        public ShortcutCaptureBox()
        {
            IsReadOnly = true;
            IsReadOnlyCaretVisible = false;
            Cursor = Cursors.Hand;
            VerticalContentAlignment = VerticalAlignment.Center;
            FontFamily = new FontFamily("Consolas, Microsoft YaHei UI");
            Text = "点击后按下组合键";
            Foreground = Brushes.Gray;
            ToolTip = "点击此处，然后按下想要的组合键。Esc 取消，Backspace 清空。";
        }

        /// <summary>是否处于捕获状态。</summary>
        public bool IsCapturing { get; private set; }

        /// <summary>捕获到的组合键。</summary>
        public KeyChord Chord
        {
            get { return _chord; }
            set { _chord = value; RefreshText(); }
        }

        /// <summary>成功捕获一个可绑定组合键。</summary>
        public event EventHandler<KeyChord> ChordCaptured;

        /// <summary>用户取消捕获。</summary>
        public event EventHandler CaptureCancelled;

        /// <summary>用户要求清空。</summary>
        public event EventHandler Cleared;

        public void BeginCapture()
        {
            IsCapturing = true;
            Background = CaptureBrush;
            Foreground = Brushes.Black;
            Text = "请按下组合键…（Esc 取消）";
            Focus();
            SelectAll();
        }

        public void EndCapture()
        {
            IsCapturing = false;
            Background = NormalBrush;
            RefreshText();
        }

        public void ClearChord()
        {
            _chord = KeyChord.Empty;
            EndCapture();
            OnCleared();
        }

        private void RefreshText()
        {
            if (IsCapturing) return;
            Foreground = _chord.IsValid ? Brushes.Black : Brushes.Gray;
            Text = _chord.IsValid ? _chord.ToDisplayString() : "未绑定";
        }

        private void OnCleared()
        {
            EventHandler h = Cleared;
            if (h != null) h(this, EventArgs.Empty);
        }

        protected override void OnMouseLeftButtonUp(MouseButtonEventArgs e)
        {
            base.OnMouseLeftButtonUp(e);
            if (!IsCapturing) BeginCapture();
        }

        protected override void OnGotFocus(RoutedEventArgs e)
        {
            base.OnGotFocus(e);
            if (!IsCapturing) BeginCapture();
        }

        protected override void OnLostFocus(RoutedEventArgs e)
        {
            base.OnLostFocus(e);
            if (IsCapturing) EndCapture();
        }

        protected override void OnPreviewKeyDown(KeyEventArgs e)
        {
            if (!IsCapturing)
            {
                // 非捕获状态下按任意键即进入捕获，减少一次点击
                BeginCapture();
            }

            Key key = e.Key == Key.System ? e.SystemKey : e.Key;

            if (key == Key.Escape)
            {
                e.Handled = true;
                EndCapture();
                EventHandler h = CaptureCancelled;
                if (h != null) h(this, EventArgs.Empty);
                return;
            }

            if (key == Key.Back || key == Key.Delete)
            {
                e.Handled = true;
                ClearChord();
                return;
            }

            // 只按下修饰键时继续等待主键
            if (IsModifierKey(key))
            {
                e.Handled = true;
                return;
            }

            e.Handled = true;

            int vk = KeyInterop.VirtualKeyFromKey(key);
            if (vk <= 0)
            {
                Text = "无法识别的按键";
                return;
            }

            KeyModifiers mods = KeyModifiers.None;
            // 注意：本程序集有 PPTShortcutMaster.AddIn.Keyboard 命名空间，
            // 会遮蔽 WPF 的 System.Windows.Input.Keyboard，因此这里必须全限定。
            ModifierKeys mk = System.Windows.Input.Keyboard.Modifiers;
            if ((mk & ModifierKeys.Control) == ModifierKeys.Control) mods |= KeyModifiers.Control;
            if ((mk & ModifierKeys.Alt) == ModifierKeys.Alt) mods |= KeyModifiers.Alt;
            if ((mk & ModifierKeys.Shift) == ModifierKeys.Shift) mods |= KeyModifiers.Shift;
            if ((mk & ModifierKeys.Windows) == ModifierKeys.Windows) mods |= KeyModifiers.Windows;

            KeyChord chord = new KeyChord(mods, vk);
            _chord = chord;
            RefreshText();

            EventHandler<KeyChord> handler = ChordCaptured;
            if (handler != null) handler(this, chord);
        }

        private static bool IsModifierKey(Key key)
        {
            switch (key)
            {
                case Key.LeftCtrl:
                case Key.RightCtrl:
                case Key.LeftShift:
                case Key.RightShift:
                case Key.LeftAlt:
                case Key.RightAlt:
                case Key.LWin:
                case Key.RWin:
                    return true;
                default:
                    return false;
            }
        }
    }
}
