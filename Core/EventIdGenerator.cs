using System;
using System.Threading;
using System.Text;

namespace REINFSignerPedroV2.Core
{
    public static class EventIdGenerator
    {
        private static int _seq;

        /// <summary>
        /// Gera ID do evento no formato:
        /// ID{tpInsc}{nrInscPad}{yyyyMMddHHmmss}{seq5}
        /// - tpInsc: 1=CNPJ, 2=CPF (outros seguem regra do tamanho 11).
        /// - nrInscPad: 14 dígitos para CNPJ, 11 para CPF (limpo, pad/trunc).
        /// - seq5: contador 00001..99999 (cíclico) thread-safe.
        /// </summary>
        public static string Generate(byte tpInsc, string nrInsc)
        {
            var digits = OnlyDigits(nrInsc);
            int len = (tpInsc == 1) ? 14 : 11;
            if (digits.Length < len) digits = digits.PadRight(len, '0');
            else if (digits.Length > len) digits = digits.Substring(0, len);

            string now = DateTime.Now.ToString("yyyyMMddHHmmss");

            // 00001..99999 cíclico
            int seq = Interlocked.Increment(ref _seq);
            seq = ((seq - 1) % 99999) + 1;
            string q = seq.ToString("D5");

            return $"ID{tpInsc}{digits}{now}{q}";
        }

        private static string OnlyDigits(string? s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            var sb = new StringBuilder(s.Length);
            foreach (var ch in s) if (ch >= '0' && ch <= '9') sb.Append(ch);
            return sb.ToString();
        }
    }
}
