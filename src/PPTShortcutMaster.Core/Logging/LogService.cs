using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Threading;

namespace PPTShortcutMaster.Core.Logging
{
    public enum LogLevel
    {
        Debug = 0,
        Info = 1,
        Warning = 2,
        Error = 3,
        Off = 4
    }

    public sealed class LogEntry
    {
        public DateTime Utc { get; set; }
        public LogLevel Level { get; set; }
        public string Source { get; set; }
        public string Message { get; set; }
        public string ExceptionText { get; set; }

        public string Format()
        {
            StringBuilder sb = new StringBuilder();
            sb.Append(Utc.ToLocalTime().ToString("yyyy-MM-dd HH:mm:ss.fff", CultureInfo.InvariantCulture));
            sb.Append(" [").Append(Level.ToString().ToUpperInvariant()).Append("] ");
            if (!string.IsNullOrEmpty(Source)) sb.Append(Source).Append(" - ");
            sb.Append(Message);
            if (!string.IsNullOrEmpty(ExceptionText))
            {
                sb.Append(Environment.NewLine);
                sb.Append(ExceptionText);
            }
            return sb.ToString();
        }
    }

    /// <summary>
    /// 日志服务（FR-015）。
    ///
    /// 关键约束：键盘钩子回调可能间接调用到这里，因此写入路径必须非阻塞——
    /// 所有条目先进内存队列，由后台线程批量落盘。UI 通过 <see cref="EntryAdded"/> 订阅实时日志。
    /// </summary>
    public sealed class LogService : IDisposable
    {
        private const long MaxFileBytes = 5L * 1024 * 1024;
        private const int RingCapacity = 800;

        private static readonly LogService _instance = new LogService();
        public static LogService Instance { get { return _instance; } }

        private readonly BlockingCollection<LogEntry> _queue = new BlockingCollection<LogEntry>(new ConcurrentQueue<LogEntry>());
        private readonly LinkedList<LogEntry> _ring = new LinkedList<LogEntry>();
        private readonly object _ringLock = new object();
        private readonly object _writeLock = new object();
        private readonly Thread _worker;
        private volatile LogLevel _minLevel = LogLevel.Info;
        private volatile bool _disposed;

        public event EventHandler<LogEntry> EntryAdded;

        private LogService()
        {
            _worker = new Thread(WorkerLoop);
            _worker.IsBackground = true;      // 绝不阻止 PowerPoint 退出
            _worker.Name = "PptShortcutMaster.Log";
            _worker.Start();
        }

        public LogLevel MinLevel
        {
            get { return _minLevel; }
            set { _minLevel = value; }
        }

        public static LogLevel ParseLevel(string text, LogLevel fallback)
        {
            if (string.IsNullOrWhiteSpace(text)) return fallback;
            LogLevel l;
            return Enum.TryParse(text.Trim(), true, out l) ? l : fallback;
        }

        public void Write(LogLevel level, string source, string message, Exception ex)
        {
            if (_disposed || level < _minLevel || _minLevel == LogLevel.Off) return;
            if (string.IsNullOrEmpty(message)) return;

            LogEntry entry = new LogEntry
            {
                Utc = DateTime.UtcNow,
                Level = level,
                Source = source,
                Message = message,
                ExceptionText = ex != null ? ex.ToString() : null
            };

            lock (_ringLock)
            {
                _ring.AddLast(entry);
                while (_ring.Count > RingCapacity) _ring.RemoveFirst();
            }

            // InvalidOperationException 已涵盖 ObjectDisposedException（队列已完成/已释放）
            try { _queue.Add(entry); }
            catch (InvalidOperationException) { }

            EventHandler<LogEntry> h = EntryAdded;
            if (h != null)
            {
                try { h(this, entry); } catch { }
            }
        }

        public void Debug(string source, string message) { Write(LogLevel.Debug, source, message, null); }
        public void Info(string source, string message) { Write(LogLevel.Info, source, message, null); }
        public void Warning(string source, string message) { Write(LogLevel.Warning, source, message, null); }
        public void Error(string source, string message) { Write(LogLevel.Error, source, message, null); }

        public void Debug(string source, string message, Exception ex) { Write(LogLevel.Debug, source, message, ex); }
        public void Info(string source, string message, Exception ex) { Write(LogLevel.Info, source, message, ex); }
        public void Warning(string source, string message, Exception ex) { Write(LogLevel.Warning, source, message, ex); }
        public void Error(string source, string message, Exception ex) { Write(LogLevel.Error, source, message, ex); }

        /// <summary>取最近 n 条日志，供设置窗口的"运行日志"页显示。</summary>
        public List<LogEntry> Recent(int count)
        {
            lock (_ringLock)
            {
                List<LogEntry> all = new List<LogEntry>(_ring);
                if (count <= 0 || all.Count <= count) return all;
                return all.GetRange(all.Count - count, count);
            }
        }

        public static string CurrentFilePath
        {
            get
            {
                return Path.Combine(Config.AppPaths.LogsDir,
                    "pptsm-" + DateTime.Now.ToString("yyyyMMdd", CultureInfo.InvariantCulture) + ".log");
            }
        }

        private void WorkerLoop()
        {
            List<LogEntry> batch = new List<LogEntry>(64);
            try
            {
                while (!_queue.IsCompleted)
                {
                    LogEntry entry;
                    try
                    {
                        if (!_queue.TryTake(out entry, 500))
                        {
                            if (batch.Count > 0) { Flush(batch); }
                            continue;
                        }
                    }
                    catch (ObjectDisposedException) { break; }
                    // ObjectDisposedException 派生自 InvalidOperationException，必须先捕获派生类型

                    batch.Add(entry);
                    // 顺带清空队列中已积压的条目，合并成一次磁盘写入
                    LogEntry extra;
                    while (batch.Count < 128 && _queue.TryTake(out extra)) batch.Add(extra);
                    Flush(batch);
                }
            }
            catch (ThreadAbortException) { }
            catch { }
            finally
            {
                try { Flush(batch); } catch { }
            }
        }

        private void Flush(List<LogEntry> batch)
        {
            if (batch.Count == 0) return;
            try
            {
                StringBuilder sb = new StringBuilder();
                foreach (LogEntry e in batch)
                {
                    sb.Append(e.Format());
                    sb.Append(Environment.NewLine);
                }
                string text = sb.ToString();

                // _writeLock 同时保护后台线程与 FlushSync() 的写入，避免两处交错
                lock (_writeLock)
                {
                    Config.AppPaths.EnsureDirectories();
                    string path = CurrentFilePath;
                    RollIfNeeded(path);
                    File.AppendAllText(path, text, new UTF8Encoding(false));
                }
            }
            catch
            {
                // 日志失败绝不能影响 PowerPoint
            }
            finally
            {
                batch.Clear();
            }
        }

        /// <summary>
        /// 同步排空队列并写盘。
        /// 用于加载项卸载时确保日志不丢——单例本身不销毁，
        /// 因为用户在 PowerPoint 里禁用再启用加载项会新建 Connect 实例，
        /// 但 LogService 是进程级的，Dispose 掉会让后续日志静默消失。
        /// </summary>
        public void FlushSync()
        {
            List<LogEntry> batch = new List<LogEntry>();
            LogEntry e;
            while (_queue.TryTake(out e)) batch.Add(e);
            if (batch.Count > 0) Flush(batch);
        }

        private static void RollIfNeeded(string path)
        {
            try
            {
                FileInfo fi = new FileInfo(path);
                if (!fi.Exists || fi.Length < MaxFileBytes) return;
                string rolled = path + "." + DateTime.Now.ToString("HHmmss", CultureInfo.InvariantCulture) + ".old";
                if (File.Exists(rolled)) File.Delete(rolled);
                File.Move(path, rolled);
            }
            catch { }
        }

        public void Dispose()
        {
            if (_disposed) return;
            _disposed = true;
            try { _queue.CompleteAdding(); } catch { }
            try
            {
                if (_worker != null && _worker.IsAlive) _worker.Join(1000);
            }
            catch { }
            try { _queue.Dispose(); } catch { }
        }
    }
}
