using System;
using System.IO;
using System.Text;
using System.Drawing;
using System.Windows.Forms;

namespace REINFSignerPedroV2.Core
{
    public interface IAppLogger
    {
        void Info(string msg);
        void Debug(string msg);
        void Warn(string msg);
        void Error(string msg);
        void Success(string msg);
    }

    public sealed class RollingFileLogger : IAppLogger
    {
        private readonly string _file;
        private readonly object _lock = new();

        public RollingFileLogger(string path)
        {
            _file = path;
            var dir = Path.GetDirectoryName(path);
            if (!string.IsNullOrEmpty(dir)) Directory.CreateDirectory(dir);
        }

        private static string Clean(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace('\u00A0', ' ').Replace("\u200B", "");
            return s.Trim();
        }

        private void Write(string level, string msg)
        {
            lock (_lock)
            {
                File.AppendAllText(
                    _file,
                    $"[{DateTime.Now:HH:mm}] {level} {Clean(msg)}{Environment.NewLine}",
                    Encoding.UTF8
                );
            }
        }

        public void Info(string msg) => Write("INFO ", msg);
        public void Debug(string msg) => Write("DEBUG", msg);
        public void Warn(string msg) => Write("WARN ", msg);
        public void Error(string msg) => Write("ERROR", msg);
        public void Success(string msg) => Write("SUCC ", msg);
    }

    public sealed class WinFormsRichTextBoxLogger : IAppLogger
    {
        private readonly RichTextBox _rtb;
        private readonly SynchronizationContext? _ctx;

        public WinFormsRichTextBoxLogger(RichTextBox rtb)
        {
            _rtb = rtb;
            _ctx = SynchronizationContext.Current;
        }

        private static string Clean(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace('\u00A0', ' ').Replace("\u200B", "");
            // evita quebras gigantes na UI
            if (s.Length > 800)
            {
                var head = s[..Math.Min(450, s.Length)];
                var tail = s[^Math.Min(250, s.Length)..];
                s = head + Environment.NewLine + "… (conteúdo encurtado) …" + Environment.NewLine + tail;
            }
            return s.Trim();
        }

        private void Append(string prefix, string msg)
        {
            void Do()
            {
                _rtb.SelectionColor = prefix switch
                {
                    "ERROR" => Color.Firebrick,
                    "WARN " => Color.RoyalBlue,
                    "DEBUG" => Color.DimGray,
                    "SUCC " => Color.ForestGreen,
                    _ => Color.Black
                };
                _rtb.AppendText($"[{DateTime.Now:HH:mm}] {prefix} {Clean(msg)}{Environment.NewLine}");
                _rtb.SelectionColor = Color.Black;
                _rtb.ScrollToCaret();
            }

            if (_ctx != null) _ctx.Post(_ => Do(), null); else Do();
        }

        public void Info(string msg) => Append("INFO ", msg);
        public void Debug(string msg) => Append("DEBUG", msg);
        public void Warn(string msg) => Append("WARN ", msg);
        public void Error(string msg) => Append("ERROR", msg);
        public void Success(string msg) => Append("SUCC ", msg);
    }
}
