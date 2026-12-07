using System;
using System.Drawing;
using System.Windows.Forms;

namespace PPTShortcutMaster.PoC
{
    public sealed class MainForm : Form
    {
        private readonly Button _startButton;
        private readonly Button _stopButton;
        private readonly Label _statusLabel;
        private readonly TextBox _logBox;
        private KeyboardHook _hook;
        private readonly PowerPointCommandService _commands;

        public MainForm()
        {
            Text = "PPT Shortcut Master — Phase 1 PoC";
            StartPosition = FormStartPosition.CenterScreen;
            ClientSize = new Size(620, 390);
            MinimumSize = new Size(620, 390);
            Font = new Font("Segoe UI", 9F);

            _commands = new PowerPointCommandService();

            var intro = new Label
            {
                Left = 20,
                Top = 18,
                Width = 570,
                Height = 48,
                Text = "This prototype validates custom keyboard interception and PowerPoint command execution."
            };

            _statusLabel = new Label
            {
                Left = 20,
                Top = 78,
                Width = 570,
                Height = 28,
                Text = "Status: stopped",
                ForeColor = Color.DarkRed,
                Font = new Font(Font, FontStyle.Bold)
            };

            _startButton = new Button
            {
                Left = 20,
                Top = 116,
                Width = 145,
                Height = 34,
                Text = "Start listening"
            };
            _startButton.Click += StartButton_Click;

            _stopButton = new Button
            {
                Left = 178,
                Top = 116,
                Width = 145,
                Height = 34,
                Text = "Stop listening",
                Enabled = false
            };
            _stopButton.Click += StopButton_Click;

            var mapping = new Label
            {
                Left = 20,
                Top = 168,
                Width = 570,
                Height = 54,
                Text = "Ctrl+Shift+L  →  Align selected shapes left\nCtrl+Shift+C  →  PowerPoint built-in Copy command"
            };

            _logBox = new TextBox
            {
                Left = 20,
                Top = 232,
                Width = 570,
                Height = 132,
                Multiline = true,
                ReadOnly = true,
                ScrollBars = ScrollBars.Vertical,
                BackColor = Color.White
            };

            Controls.Add(intro);
            Controls.Add(_statusLabel);
            Controls.Add(_startButton);
            Controls.Add(_stopButton);
            Controls.Add(mapping);
            Controls.Add(_logBox);

            FormClosing += MainForm_FormClosing;
            Log("Ready. Start PowerPoint before testing.");
        }

        private void StartButton_Click(object sender, EventArgs e)
        {
            try
            {
                _hook = new KeyboardHook();
                _hook.ShortcutTriggered += Hook_ShortcutTriggered;
                _hook.Start();

                _startButton.Enabled = false;
                _stopButton.Enabled = true;
                _statusLabel.Text = "Status: listening (PowerPoint foreground only)";
                _statusLabel.ForeColor = Color.DarkGreen;
                Log("Keyboard hook started.");
            }
            catch (Exception ex)
            {
                Log("Failed to start hook: " + ex.Message);
                StopHook();
            }
        }

        private void StopButton_Click(object sender, EventArgs e)
        {
            StopHook();
            Log("Keyboard hook stopped.");
        }

        private void Hook_ShortcutTriggered(object sender, ShortcutEventArgs e)
        {
            // The hook callback never performs COM automation. It posts work to this UI thread.
            if (IsDisposed || !IsHandleCreated)
                return;

            BeginInvoke((Action)(() =>
            {
                try
                {
                    if (e.CommandId == "align_left")
                    {
                        _commands.AlignSelectedShapesLeft();
                        Log("Executed: Align selected shapes left.");
                    }
                    else if (e.CommandId == "copy")
                    {
                        _commands.ExecuteBuiltInCommand("Copy");
                        Log("Executed: built-in Copy command.");
                    }
                }
                catch (Exception ex)
                {
                    Log("Command failed: " + ex.Message);
                }
            }));
        }

        private void StopHook()
        {
            if (_hook != null)
            {
                _hook.ShortcutTriggered -= Hook_ShortcutTriggered;
                _hook.Dispose();
                _hook = null;
            }

            _startButton.Enabled = true;
            _stopButton.Enabled = false;
            _statusLabel.Text = "Status: stopped";
            _statusLabel.ForeColor = Color.DarkRed;
        }

        private void MainForm_FormClosing(object sender, FormClosingEventArgs e)
        {
            StopHook();
        }

        private void Log(string message)
        {
            _logBox.AppendText(DateTime.Now.ToString("HH:mm:ss") + "  " + message + Environment.NewLine);
        }
    }
}
