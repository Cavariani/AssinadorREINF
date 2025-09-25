using System;
using System.Globalization;
using System.Linq;

namespace REINFSignerPedroV2.Core
{
    public static class ParseUtil
    {
        public static readonly CultureInfo PtBr = CultureInfo.GetCultureInfo("pt-BR");

        public static DateTime ParseDate(string s)
        {
            if (DateTime.TryParseExact(s?.Trim(), new[] { "dd/MM/yyyy", "yyyy-MM-dd" }, PtBr, DateTimeStyles.None, out var dt))
                return dt;
            return DateTime.Parse(s!, PtBr);
        }

        /// <summary>
        /// Normaliza para "AAAA-MM".
        /// Aceita: "MM/YYYY", "YYYY/MM", "YYYY-M", "M-YYYY", "YYYY-MM", "MM-YYYY".
        /// </summary>
        public static string ToYearMonth(string s)
        {
            var t = s?.Trim();
            if (string.IsNullOrWhiteSpace(t)) return "";

            // uniformiza separador para '-'
            t = t.Replace("/", "-");
            var parts = t.Split('-', StringSplitOptions.RemoveEmptyEntries);
            if (parts.Length == 2)
            {
                // Se o primeiro tem 4 dígitos -> AAAA-MM
                if (parts[0].Length == 4 && int.TryParse(parts[0], out var y1) && int.TryParse(parts[1], out var m1) && m1 >= 1 && m1 <= 12)
                    return $"{y1:D4}-{m1:D2}";

                // Se o segundo tem 4 dígitos -> MM-AAAA
                if (parts[1].Length == 4 && int.TryParse(parts[1], out var y2) && int.TryParse(parts[0], out var m2) && m2 >= 1 && m2 <= 12)
                    return $"{y2:D4}-{m2:D2}";
            }

            // fallback: se já está em "YYYY-MM" mas mês sem zero à esquerda
            if (parts.Length == 2 && parts[0].Length == 4 && int.TryParse(parts[0], out var y) && int.TryParse(parts[1], out var m) && m >= 1 && m <= 12)
                return $"{y:D4}-{m:D2}";

            return t; // não forçamos nada além disso
        }

        public static string FmtMoneyBR2(string s) => MoneyToBR(s, 2);
        public static string FmtPercBR4(string s) => MoneyToBR(s, 4);

        public static string MoneyToBR(string s, int scale)
        {
            s = (s ?? "").Trim().Replace(" ", "");
            if (s.Count(ch => ch == ',') == 1 && s.Contains('.')) s = s.Replace(".", "");
            s = s.Replace(",", ".");
            if (!decimal.TryParse(s, NumberStyles.Number, CultureInfo.InvariantCulture, out var v))
            {
                var digits = new string(s.Where(char.IsDigit).ToArray());
                v = string.IsNullOrEmpty(digits) ? 0m : decimal.Parse(digits, CultureInfo.InvariantCulture);
            }
            var fmt = scale == 4 ? "0,0000" : "0,00";
            return v.ToString(fmt, PtBr);
        }

        public static string? MapSNOrNull(string s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;
            var v = s.Trim().ToUpperInvariant();
            if (v is "S" or "SIM" or "1" or "TRUE" or "T") return "S";
            if (v is "N" or "NAO" or "NÃO" or "0" or "FALSE" or "F") return "N";
            return null;
        }

        // ParseUtil.cs
        public static byte? MapFciFlag(string? s)
        {
            if (string.IsNullOrWhiteSpace(s)) return null;

            s = s.Trim().ToUpperInvariant();
            // valores aceitos
            if (s == "1" || s == "FCI") return 1;
            if (s == "2" || s == "SCP") return 2;

            // qualquer outra coisa (inclui "0", "N", "NAO") => não envia o campo
            return null;
        }

        public static string OnlyDigits(string s) => new string((s ?? "").Where(char.IsDigit).ToArray());
    }
}
