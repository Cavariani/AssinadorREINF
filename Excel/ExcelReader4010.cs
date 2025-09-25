using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Excel
{
    // ===== Modelo da linha =====
    public sealed class Row4010
    {
        public string CnpjContrib { get; set; } = "";

        // Estabelecimento (CNPJ). Mantive um "alias" CpfEstab para compatibilidade.
        public string CnpjEstab { get; set; } = "";
        public string CpfEstab { get => CnpjEstab; set => CnpjEstab = value; }

        public string CpfBenef { get; set; } = "";
        public string NomeBenef { get; set; } = "";
        public string DtFg { get; set; } = "";
        public string PerApur { get; set; } = "";

        public string VlrRend { get; set; } = "";
        public string VlrRendTrib { get; set; } = "";   // pode vir igual a VlrRend
        public string VlrIrrf { get; set; } = "";

        public string Rra { get; set; } = "";
        public string IndFciScp { get; set; } = "";
        public string CnpjFciScp { get; set; } = "";
        public string PercScp { get; set; } = "";
        public string IndJud { get; set; } = "";
        public string NatRend { get; set; } = "";

        public string PaisResidExt { get; set; } = "";   // opcional
    }

    public static class ExcelReader4010
    {
        // assinatura usada pelo Form1
        public static List<Row4010> Load(string excelPath, string sheet, IAppLogger? log = null)
        {
            using var fs = System.IO.File.OpenRead(excelPath);
            using var wb = new XLWorkbook(fs);

            var ws = FindWorksheet(wb, sheet) ?? throw new System.ArgumentException($"Aba '{sheet}' não encontrada.");
            var list = new List<Row4010>();

            int rowNum = 0;
            foreach (var row in ws.RowsUsed())
            {
                rowNum++;
                if (rowNum == 1) continue; // cabeçalho

                var r = new Row4010
                {
                    CnpjContrib = row.Cell("A").GetString().Trim(),
                    CnpjEstab = row.Cell("B").GetString().Trim(), // antes era CpfEstab
                    CpfBenef = row.Cell("C").GetString().Trim(),
                    NomeBenef = row.Cell("D").GetString().Trim(),
                    DtFg = row.Cell("E").GetString().Trim(),
                    PerApur = row.Cell("F").GetString().Trim(),

                    VlrRend = row.Cell("G").GetString().Trim(),
                    VlrRendTrib = row.Cell("G").GetString().Trim(), // se houver coluna específica, troque aqui
                    VlrIrrf = row.Cell("H").GetString().Trim(),

                    Rra = row.Cell("I").GetString().Trim(),
                    IndFciScp = row.Cell("J").GetString().Trim(),
                    CnpjFciScp = row.Cell("K").GetString().Trim(),
                    PercScp = row.Cell("L").GetString().Trim(),
                    IndJud = row.Cell("M").GetString().Trim(),
                    NatRend = row.Cell("N").GetString().Trim(),

                    // caso a planilha tenha a coluna O (país), ela entra; se não tiver, fica vazio
                    PaisResidExt = row.Cell("O").GetString().Trim(),
                };

                log?.Debug($"Row {rowNum}: cpfBenef={r.CpfBenef} rend={r.VlrRend}");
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
            return wb.Worksheets.FirstOrDefault(s => string.Equals(Norm(s.Name), wn, System.StringComparison.OrdinalIgnoreCase));
        }
    }
}
