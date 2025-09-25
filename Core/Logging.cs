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
        void Success(string msg); // << ADICIONADO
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

        private void Write(string level, string msg)
        {
            lock (_lock)
            {
                File.AppendAllText(
                    _file,
                    $"[{DateTime.Now:HH:mm:ss.fff}] {level} {msg}{Environment.NewLine}",
                    Encoding.UTF8
                );
            }
        }

        public void Info(string msg) => Write("INFO ", msg);
        public void Debug(string msg) => Write("DEBUG", msg);
        public void Warn(string msg) => Write("WARN ", msg);
        public void Error(string msg) => Write("ERROR", msg);
        public void Success(string msg) => Write("SUCC ", msg); // << IMPLEMENTADO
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

        private void Append(string prefix, string msg)
        {
            void Do()
            {
                _rtb.SelectionColor = prefix switch
                {
                    "ERROR" => Color.Firebrick,
                    "WARN " => Color.DarkGoldenrod,
                    "DEBUG" => Color.DimGray,
                    "SUCC " => Color.ForestGreen, // << COR PARA SUCCESS
                    _ => Color.Black
                };
                _rtb.AppendText($"[{DateTime.Now:HH:mm:ss.fff}] {prefix} {msg}{Environment.NewLine}");
                _rtb.SelectionColor = Color.Black;
                _rtb.ScrollToCaret();
            }

            if (_ctx != null) _ctx.Post(_ => Do(), null); else Do();
        }

        public void Info(string msg) => Append("INFO ", msg);
        public void Debug(string msg) => Append("DEBUG", msg);
        public void Warn(string msg) => Append("WARN ", msg);
        public void Error(string msg) => Append("ERROR", msg);
        public void Success(string msg) => Append("SUCC ", msg); // << IMPLEMENTADO
    }
}
