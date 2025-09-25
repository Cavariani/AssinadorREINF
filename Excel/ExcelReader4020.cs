using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Excel
{
    // ===== Modelo da linha (R4020) =====
    public sealed class Row4020
    {
        public string CnpjContrib { get; set; } = "";
        public string CnpjEstab { get; set; } = "";
        public string CnpjBenef { get; set; } = "";
        public string RazaoBenef { get; set; } = "";
        public string DtFg { get; set; } = "";
        public string PerApur { get; set; } = "";

        public string VlrRend { get; set; } = ""; // bruto
        public string VlrIrrf { get; set; } = "";

        public string Rra { get; set; } = "";
        public string IndFciScp { get; set; } = "";
        public string CnpjFciScp { get; set; } = "";
        public string PercScp { get; set; } = "";
        public string IndJud { get; set; } = "";
        public string NatRend { get; set; } = "";
    }

    public static class ExcelReader4020
    {
        // Layout espelhando o R4010: A..N
        public static List<Row4020> Load(string excelPath, string sheet, IAppLogger? log = null)
        {
            using var fs = System.IO.File.OpenRead(excelPath);
            using var wb = new XLWorkbook(fs);

            var ws = FindWorksheet(wb, sheet) ?? throw new ArgumentException($"Aba '{sheet}' não encontrada.");
            var list = new List<Row4020>();
            int rowNum = 0;

            foreach (var row in ws.RowsUsed())
            {
                rowNum++;
                if (rowNum == 1) continue; // cabeçalho

                var r = new Row4020
                {
                    CnpjContrib = row.Cell("A").GetString().Trim(),
                    CnpjEstab = row.Cell("B").GetString().Trim(),
                    CnpjBenef = row.Cell("C").GetString().Trim(),
                    RazaoBenef = row.Cell("D").GetString().Trim(),
                    DtFg = row.Cell("E").GetString().Trim(),
                    PerApur = row.Cell("F").GetString().Trim(),

                    VlrRend = row.Cell("G").GetString().Trim(),
                    VlrIrrf = row.Cell("H").GetString().Trim(),

                    Rra = row.Cell("I").GetString().Trim(),
                    IndFciScp = row.Cell("J").GetString().Trim(),
                    CnpjFciScp = row.Cell("K").GetString().Trim(),
                    PercScp = row.Cell("L").GetString().Trim(),
                    IndJud = row.Cell("M").GetString().Trim(),
                    NatRend = row.Cell("N").GetString().Trim(),
                };

                log?.Debug($"Row {rowNum}: cnpjBenef={r.CnpjBenef} bruto={r.VlrRend} dtFg={r.DtFg} natRend={r.NatRend}");
                list.Add(r);
            }
            return list;
        }

        private static IXLWorksheet? FindWorksheet(XLWorkbook wb, string wanted)
        {
            if (string.IsNullOrWhiteSpace(wanted)) return wb.Worksheets.FirstOrDefault();
            var ws = wb.Worksheet(wanted);
            if (ws != null) return ws;

            string Norm(string x) => new string(x.Where(c => !char.IsWhiteSpace(c) && c != '-' && c != '_').ToArray());
            var wn = Norm(wanted);
            return wb.Worksheets.FirstOrDefault(s => string.Equals(Norm(s.Name), wn, StringComparison.OrdinalIgnoreCase));
        }
    }
}
