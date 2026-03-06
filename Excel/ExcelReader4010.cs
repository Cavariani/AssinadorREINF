using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Excel
{
    public sealed class Row4010
    {
        public string CnpjContrib { get; set; } = "";
        public string CnpjEstab { get; set; } = "";
        public string CpfEstab { get => CnpjEstab; set => CnpjEstab = value; } // compat
        public string CpfBenef { get; set; } = "";
        public string NomeBenef { get; set; } = "";
        public string DtFg { get; set; } = "";
        public string PerApur { get; set; } = "";
        public string VlrRend { get; set; } = "";
        public string VlrRendTrib { get; set; } = "";
        public string VlrIrrf { get; set; } = "";
        public string Rra { get; set; } = "";
        public string IndFciScp { get; set; } = "";
        public string CnpjFciScp { get; set; } = "";
        public string PercScp { get; set; } = "";
        public string IndJud { get; set; } = "";
        public string NatRend { get; set; } = "";
        public string PaisResidExt { get; set; } = "";

        // Coluna J(10) — recibo do envio original.
        // Preenchido automaticamente pela tool após cada envio bem-sucedido,
        // ou informado manualmente pelo usuário.
        public string NrRecibo { get; set; } = "";

        // Coluna K(11) — ação de retificação, lida diretamente da planilha.
        // Valores válidos: "ENVIAR" (indRetif=1), "ALTERAR" (indRetif=2), "EXCLUIR" (R-9000).
        public string Acao { get; set; } = "";
    }

    public static class ExcelReader4010
    {
        // Valores canônicos aceitos na coluna Ação
        public const string ACAO_ENVIAR  = "ENVIAR";   // indRetif=1 — envio original obrigatório
        public const string ACAO_ALTERAR = "ALTERAR";  // indRetif=2 — retificação
        public const string ACAO_EXCLUIR = "EXCLUIR";  // gera R-9000

        public static List<Row4010> Load(string excelPath, string sheet, IAppLogger? log = null)
        {
            using var fs = System.IO.File.OpenRead(excelPath);
            using var wb = new XLWorkbook(fs);

            var ws = FindWorksheet(wb, sheet)
                     ?? throw new System.ArgumentException($"Aba '{sheet}' não encontrada.");
            var list = new List<Row4010>();

            foreach (var row in ws.RowsUsed().Where(r => r.RowNumber() >= 2))
            {
                int rnum = row.RowNumber();

                string GS(string col) =>
                    ParseUtil.CleanInvisibles(row.Cell(col).GetString()?.Trim() ?? "");
                string DIG(string col) => ParseUtil.OnlyDigits(GS(col));

                // ── Fix centavos ────────────────────────────────────────────────────────
                // GetString() pode retornar "100,0999..." para células numéricas do Excel.
                // Lemos como double e convertemos via decimal para evitar erro cumulativo.
                string ReadMoney(string col)
                {
                    var cell = row.Cell(col);
                    if (cell.TryGetValue<double>(out var d))
                    {
                        var dec = Math.Round((decimal)d, 2, MidpointRounding.AwayFromZero);
                        return dec.ToString("0.00", new CultureInfo("pt-BR"));
                    }
                    return ParseUtil.CleanInvisibles(cell.GetString()?.Trim() ?? "");
                }

                string ReadPerApur(string col)
                {
                    if (row.Cell(col).TryGetValue<System.DateTime>(out var dt))
                        return dt.ToString("yyyy-MM");
                    return ParseUtil.ToYearMonth(GS(col));
                }

                string ReadDate(string col)
                {
                    if (row.Cell(col).TryGetValue<System.DateTime>(out var dt))
                        return dt.ToString("yyyy-MM-dd");
                    var s = GS(col);
                    return string.IsNullOrEmpty(s)
                        ? ""
                        : ParseUtil.ParseDate(s).ToString("yyyy-MM-dd");
                }

                // ── Coluna K(11): Ação ──────────────────────────────────────────────────
                var acaoRaw = GS("K").ToUpperInvariant();
                var acaoNorm = acaoRaw switch
                {
                    "ENVIAR"    => ACAO_ENVIAR,
                    "INCLUIR"   => ACAO_ENVIAR,   // alias
                    "NOVO"      => ACAO_ENVIAR,   // alias
                    "ALTERAR"   => ACAO_ALTERAR,
                    "RETIFICAR" => ACAO_ALTERAR,  // alias
                    "EXCLUIR"   => ACAO_EXCLUIR,
                    "DELETAR"   => ACAO_EXCLUIR,  // alias
                    _           => acaoRaw        // preserva para validação posterior
                };

                var r = new Row4010
                {
                    PerApur = ReadPerApur("A"),
                    CnpjEstab = DIG("B"),
                    CpfBenef = DIG("C"),
                    DtFg = ReadDate("D"),
                    VlrRend = ReadMoney("E"),
                    VlrRendTrib = ReadMoney("F"),
                    VlrIrrf = ReadMoney("G"),
                    NatRend  = ParseUtil.OnlyDigits(GS("H")),  // H(8)
                    IndJud   = GS("I").ToUpperInvariant() switch // I(9)
                    {
                        "S" => "S",
                        "N" => "N",
                        _ => "N"   // vazio ou desconhecido → N
                    },
                    NrRecibo = GS("J"),                          // J(10)
                    Acao     = acaoNorm,                         // K(11) — normalizado acima
                };

                // Fallback: se F vazia usa o bruto como tributável
                if (string.IsNullOrWhiteSpace(r.VlrRendTrib))
                    r.VlrRendTrib = r.VlrRend;

                // Deriva raiz CNPJ do contribuinte
                if (!string.IsNullOrWhiteSpace(r.CnpjEstab))
                    r.CnpjContrib = r.CnpjEstab.Length >= 8
                        ? r.CnpjEstab[..8]
                        : r.CnpjEstab;

                // Ignora linha totalmente vazia
                bool empty =
                    string.IsNullOrWhiteSpace(r.PerApur) &&
                    string.IsNullOrWhiteSpace(r.CnpjEstab) &&
                    string.IsNullOrWhiteSpace(r.CpfBenef) &&
                    string.IsNullOrWhiteSpace(r.DtFg) &&
                    string.IsNullOrWhiteSpace(r.VlrRend);
                if (empty) continue;

                // ── Validação obrigatória da Ação ──────────────────────────────────────
                if (string.IsNullOrWhiteSpace(r.Acao))
                    throw new InvalidOperationException(
                        $"Erro Crítico: Ação não definida na Linha {rnum}. " +
                        $"Preencha a coluna K com ENVIAR, ALTERAR ou EXCLUIR.");
                if (r.Acao != ACAO_ENVIAR && r.Acao != ACAO_ALTERAR && r.Acao != ACAO_EXCLUIR)
                    throw new InvalidOperationException(
                        $"Erro Crítico: Ação desconhecida '{r.Acao}' na Linha {rnum}. " +
                        $"Use ENVIAR, ALTERAR ou EXCLUIR.");

                // Para ENVIAR (inclusão original): qualquer recibo existente é ignorado
                if (r.Acao == ACAO_ENVIAR)
                    r.NrRecibo = "";

                if (r.NatRend.Length != 5 && !string.IsNullOrEmpty(r.NatRend))
                    log?.Warn($"R4010 L{rnum}: natRend '{r.NatRend}' deve ter 5 dígitos (Tabela 01).");
                if (!string.IsNullOrWhiteSpace(r.PerApur) &&
                    (r.PerApur.Length != 7 || r.PerApur[4] != '-'))
                    log?.Warn($"R4010 L{rnum}: perApur '{r.PerApur}' deveria ser YYYY-MM.");

                log?.Debug($"R4010 L{rnum}: cpf={r.CpfBenef} bruto={r.VlrRend} " +
                           $"trib={r.VlrRendTrib} irrf={r.VlrIrrf} dtFg={r.DtFg} " +
                           $"nat={r.NatRend} recibo={r.NrRecibo} acao={r.Acao}");
                list.Add(r);
            }

            return list;
        }

        /// <summary>
        /// Escreve o nrRecibo de volta na coluna J(10) da planilha para a linha indicada.
        /// rowNumber é 1-based (ex: 2 = primeira linha de dados).
        /// </summary>
        public static void WriteRecibo(
            string excelPath, string sheet, int rowNumber, string nrRecibo)
        {
            using var fs = System.IO.File.Open(
                excelPath, System.IO.FileMode.Open, System.IO.FileAccess.ReadWrite);
            using var wb = new XLWorkbook(fs);
            var ws = FindWorksheet(wb, sheet)
                     ?? throw new System.ArgumentException($"Aba '{sheet}' não encontrada.");
            ws.Cell(rowNumber, "J").Value = nrRecibo;  // J(10)
            wb.Save();
        }

        private static IXLWorksheet? FindWorksheet(XLWorkbook wb, string wanted)
        {
            var ws = wb.Worksheet("R-4010") ?? wb.Worksheet(wanted);
            if (ws != null) return ws;
            string Norm(string x) => new string(
                (x ?? "").Where(c => !char.IsWhiteSpace(c) && c != '-' && c != '_').ToArray());
            var wn = Norm(wanted);
            return wb.Worksheets.FirstOrDefault(s =>
                string.Equals(Norm(s.Name), wn, System.StringComparison.OrdinalIgnoreCase));
        }
    }
}