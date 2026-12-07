using System;
using System.Collections.Concurrent;
using System.Runtime.InteropServices;
using System.Windows.Forms;
using PPTShortcutMaster.Core.Logging;

namespace PPTShortcutMaster.Office
{
    /// <summary>
    /// 把工作投递到 PowerPoint UI（STA）线程执行。
    ///
    /// 为什么需要：键盘钩子回调运行在钩子线程上，而 PowerPoint 对象模型是 STA 的，
    /// 跨线程调用 COM 会导致失败或行为不确定（规划 §3.2、§13 "COM 跨线程调用"风险）。
    /// 这里用一个 message-only 窗口 + PostMessage 实现零依赖的线程调度，
    /// 避免引入 WPF Dispatcher 或 SynchronizationContext（Office 宿主默认不安装它们）。
    /// </summary>
    public sealed class UiThreadDispatcher : NativeWindow, IDisposable
    {
        private const string LogSource = "Dispatcher";
        private const int WM_APP_DRAIN = 0x8000 + 42;
        private static readonly IntPtr HWND_MESSAGE = new IntPtr(-3);

        private readonly ConcurrentQueue<Action> _pending = new ConcurrentQueue<Action>();
        private int _ownerThreadId;
        private bool _created;
        private bool _disposed;

        /// <summary>必须在 PowerPoint UI 线程上调用。</summary>
        public void Initialize()
        {
            if (_created) return;
            _ownerThreadId = GetCurrentThreadId();

            CreateParams cp = new CreateParams();
            cp.Caption = "PPTShortcutMaster.UiDispatcher";
            cp.Parent = HWND_MESSAGE;      // message-only：不出现在任务栏与窗口枚举中
            CreateHandle(cp);
            _created = true;

            LogService.Instance.Info(LogSource,
                "UI 线程调度器已就绪 (hwnd=0x" + Handle.ToInt64().ToString("X") +
                ", thread=" + _ownerThreadId + ")。");
        }

        public bool IsCreated { get { return _created; } }

        public int OwnerThreadId { get { return _ownerThreadId; } }

        public bool IsOnOwnerThread { get { return _created && GetCurrentThreadId() == _ownerThreadId; } }

        public int PendingCount { get { return _pending.Count; } }

        /// <summary>
        /// 投递一个动作到 UI 线程。可在任意线程调用，且不阻塞。
        /// 若当前已在 UI 线程且要求同步执行，可直接调用 <see cref="RunInline"/>。
        /// </summary>
        public void Post(Action action)
        {
            if (action == null || _disposed || !_created) return;
            _pending.Enqueue(action);
            PostMessage(Handle, WM_APP_DRAIN, IntPtr.Zero, IntPtr.Zero);
        }

        /// <summary>同步执行（仅限已在 UI 线程时使用，例如界面按钮点击）。</summary>
        public void RunInline(Action action)
        {
            if (action == null) return;
            if (IsOnOwnerThread) action();
            else Post(action);
        }

        protected override void WndProc(ref Message m)
        {
            if (m.Msg == WM_APP_DRAIN)
            {
                Drain();
                return;    // 消息已消费，不传递给默认处理
            }
            base.WndProc(ref m);
        }

        /// <summary>执行队列中的所有动作。每个动作独立捕获异常，避免一个失败影响后续。</summary>
        public int Drain()
        {
            int executed = 0;
            // 限制单轮处理数量，防止极端情况下长时间占用 UI 线程
            int guard = 0;
            Action action;
            while (guard++ < 256 && _pending.TryDequeue(out action))
            {
                executed++;
                try
                {
                    action();
                }
                catch (Exception ex)
                {
                    LogService.Instance.Error(LogSource, "UI 线程任务执行异常", ex);
                }
            }
            return executed;
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try
            {
                Action action;
                while (_pending.TryDequeue(out action)) { }
                if (_created) DestroyHandle();
            }
            catch (Exception ex)
            {
                LogService.Instance.Warning(LogSource, "释放调度器失败：" + ex.Message);
            }
            _created = false;
        }

        [DllImport("user32.dll", SetLastError = true)]
        [return: MarshalAs(UnmanagedType.Bool)]
        private static extern bool PostMessage(IntPtr hWnd, int msg, IntPtr wParam, IntPtr lParam);

        [DllImport("kernel32.dll")]
        private static extern int GetCurrentThreadId();
    }
}
