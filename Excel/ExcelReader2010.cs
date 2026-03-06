using System;
using System.Collections.Generic;
using System.Linq;
using ClosedXML.Excel;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Excel
{
    // ===== Modelo da linha (R2010) — layout Aldenora =====
    public sealed class Row2010
    {
        public string CnpjContrib { get; set; } = "";   // derivado dos 8 primeiros dígitos do CNPJ do Estabelecimento
        public string CnpjEstabTom { get; set; } = "";  // B
        public string IndObra { get; set; } = "";       // D (0/1)
        public string CnpjPrestador { get; set; } = ""; // C
        public string PerApur { get; set; } = "";       // A (AAAA-MM)
        public string NumNF { get; set; } = "";         // F
        public string DtEmissaoNF { get; set; } = "";   // G (AAAA-MM-DD)
        public string VlrBrutoNF { get; set; } = "";    // H
        public string TpServ { get; set; } = "";        // I (Tabela 06 – 9 dígitos)
        public string VlrBaseRet { get; set; } = "";    // J
        public string VlrRetencao { get; set; } = "";   // K (lido mas NÃO utilizado no cálculo; builder recalcula)
        public string IndCPRB { get; set; } = "";       // E (0/1)
        public string ObsNF { get; set; } = "";         // opcional (não vem no layout Aldenora)
        public string SerieNF { get; set; } = "";       // opcional (não vem no layout Aldenora)

        // Coluna L(12) — recibo do envio original, preenchido automaticamente após envio aceito.
        public string NrRecibo { get; set; } = "";
        // Coluna M(13) — ação de retificação: ALTERAR (indRetif=2) ou EXCLUIR (R-9000), ou vazio.
        public string Acao { get; set; } = "";
        // Número da linha na planilha Excel (1-based), preenchido pelo loader.
        public int RowNumber { get; set; }
    }

    public static class ExcelReader2010
    {
        public const string ACAO_ENVIAR  = "ENVIAR";   // indRetif=1 — envio original obrigatório
        public const string ACAO_ALTERAR = "ALTERAR";  // indRetif=2 — retificação
        public const string ACAO_EXCLUIR = "EXCLUIR";  // gera R-9000

        public static List<Row2010> Load(string excelPath, string sheet, IAppLogger? log = null)
        {
            using var fs = System.IO.File.OpenRead(excelPath);
            using var wb = new XLWorkbook(fs);

            // Preferimos a aba "R-2010" para espelhar a planilha da Aldenora.
            var ws = FindWorksheet(wb, "R-2010");
            if (ws is null) ws = FindWorksheet(wb, sheet);
            ws ??= wb.Worksheets.FirstOrDefault();
            if (ws is null) throw new ArgumentException($"Aba '{sheet}' não encontrada.");

            var list = new List<Row2010>();

            // Leitura a partir da linha 2 (1 = cabeçalho)
            foreach (var row in ws.RowsUsed().Where(r => r.RowNumber() >= 2))
            {
                int rnum = row.RowNumber();

                string GS(int col) => ParseUtil.CleanInvisibles(row.Cell(col).GetString());
                string DIG(int col) => ParseUtil.OnlyDigits(GS(col));

                string ReadPerApur(int col)
                {
                    if (row.Cell(col).TryGetValue<DateTime>(out var dt))
                        return dt.ToString("yyyy-MM");
                    var raw = GS(col);
                    return ParseUtil.ToYearMonth(raw);
                }

                string ReadDateYMD(int col)
                {
                    if (row.Cell(col).TryGetValue<DateTime>(out var dt))
                        return dt.ToString("yyyy-MM-dd");
                    var s = GS(col);
                    if (string.IsNullOrWhiteSpace(s)) return "";
                    try { return ParseUtil.ParseDate(s).ToString("yyyy-MM-dd"); }
                    catch { return s; }
                }

                // Normaliza textos do tipo "0 - Não é contribuinte ..." / "1 - É contribuinte ..."
                // Mapear "0 - ..." / "1 - ..." / "0" / "1" para "0"/"1" sem ser enganado por "3,5%"
                string Map01FromText(string s)
                {
                    s = ParseUtil.CleanInvisibles(s ?? string.Empty).Trim();

                    if (string.IsNullOrEmpty(s))
                        return "0";

                    // Se a célula vier NUMÉRICA (0 ou 1), respeita
                    if (int.TryParse(s, out var n))
                        return (n == 1) ? "1" : "0";

                    // Pega somente o trecho antes do primeiro hífen, se existir
                    var head = s;
                    var dash = s.IndexOfAny(new[] { '-', '–', '—' });
                    if (dash > 0) head = s.Substring(0, dash);

                    head = head.Trim();

                    // Se o primeiro caractere útil for '1', é CPRB=SIM
                    if (head.Length > 0 && head[0] == '1')
                        return "1";

                    // fallback: se começar com '0', é NÃO
                    if (head.Length > 0 && head[0] == '0')
                        return "0";

                    // fallback final: se contiver "1" logo no começo (antes de letras), considere 1
                    // (evita ser enganado por "3,5%" no fim do texto)
                    for (int i = 0; i < head.Length; i++)
                    {
                        var c = head[i];
                        if (char.IsWhiteSpace(c)) continue;
                        if (char.IsDigit(c)) return (c == '1') ? "1" : "0";
                        break;
                    }

                    return "0";
                }


                // Tabela 06: extrai SOMENTE dígitos do início; usa 9 dígitos (gateway exige 9)
                string ReadTpServ9(int col)
                {
                    var raw = ParseUtil.CleanInvisibles(row.Cell(col).GetString());
                    var digits = new string((raw ?? "").Where(char.IsDigit).ToArray());
                    if (string.IsNullOrWhiteSpace(digits)) return "";
                    if (digits.Length > 9) digits = digits.Substring(0, 9);
                    return digits;
                }

                // Coluna M(13) — Ação
                var acaoRaw = GS(13).ToUpperInvariant();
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

                var r = new Row2010
                {
                    // A..K
                    PerApur = ReadPerApur(1),            // A
                    CnpjEstabTom = DIG(2),               // B
                    CnpjPrestador = DIG(3),              // C
                    IndObra = Map01FromText(GS(4)),      // D
                    IndCPRB = Map01FromText(GS(5)),      // E  (deriva alíquota no builder)
                    NumNF = GS(6),                       // F
                    DtEmissaoNF = ReadDateYMD(7),        // G
                    VlrBrutoNF = GS(8),                  // H
                    TpServ = ReadTpServ9(9),             // I (9 dígitos)
                    VlrBaseRet = GS(10),                 // J
                    VlrRetencao = GS(11),                // K (lido, mas não usado)

                    // Campos não presentes no layout Aldenora
                    ObsNF = "",
                    SerieNF = "",

                    NrRecibo  = GS(12),      // L
                    Acao      = acaoNorm,    // M (normalizado)
                    RowNumber = rnum
                };

                // CNPJ base do contribuinte (8 primeiros do estabelecimento)
                if (!string.IsNullOrWhiteSpace(r.CnpjEstabTom))
                    r.CnpjContrib = r.CnpjEstabTom.Length >= 8 ? r.CnpjEstabTom.Substring(0, 8) : r.CnpjEstabTom;

                // Linha vazia? ignora
                bool empty =
                    string.IsNullOrWhiteSpace(r.PerApur) &&
                    string.IsNullOrWhiteSpace(r.CnpjEstabTom) &&
                    string.IsNullOrWhiteSpace(r.CnpjPrestador) &&
                    string.IsNullOrWhiteSpace(r.NumNF) &&
                    string.IsNullOrWhiteSpace(r.DtEmissaoNF);
                if (empty) continue;

                // ── Validação obrigatória da Ação ──────────────────────────────────────
                if (string.IsNullOrWhiteSpace(r.Acao))
                    throw new InvalidOperationException(
                        $"Erro Crítico: Ação não definida na Linha {rnum}. " +
                        $"Preencha a coluna M com ENVIAR, ALTERAR ou EXCLUIR.");
                if (r.Acao != ACAO_ENVIAR && r.Acao != ACAO_ALTERAR && r.Acao != ACAO_EXCLUIR)
                    throw new InvalidOperationException(
                        $"Erro Crítico: Ação desconhecida '{r.Acao}' na Linha {rnum}. " +
                        $"Use ENVIAR, ALTERAR ou EXCLUIR.");

                // Para ENVIAR (inclusão original): qualquer recibo existente é ignorado
                if (r.Acao == ACAO_ENVIAR)
                    r.NrRecibo = "";

                log?.Debug($"R2010 R{rnum}: estab={r.CnpjEstabTom} prest={r.CnpjPrestador} nf={r.NumNF} dt={r.DtEmissaoNF} perApur={r.PerApur} tpServ={r.TpServ} recibo={r.NrRecibo} acao={r.Acao}");
                list.Add(r);
            }

            return list;
        }

        /// <summary>
        /// Escreve o nrRecibo na coluna L(12) da planilha para a linha indicada.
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
            ws.Cell(rowNumber, 12).Value = nrRecibo;  // L(12)
            wb.Save();
        }

        private static IXLWorksheet? FindWorksheet(XLWorkbook wb, string? wanted)
        {
            if (!string.IsNullOrWhiteSpace(wanted))
            {
                var ws = wb.Worksheet(wanted);
                if (ws != null) return ws;
            }

            // tolera variações como R-2010 / R2010
            string Norm(string x) => new string((x ?? "").Where(c => !char.IsWhiteSpace(c) && c != '-' && c != '_').ToArray());
            var candidates = new[] { "R-2010", "R2010" };
            foreach (var name in candidates)
            {
                var w = wb.Worksheets.FirstOrDefault(s => string.Equals(Norm(s.Name), Norm(name), StringComparison.OrdinalIgnoreCase));
                if (w != null) return w;
            }
            return null;
        }
    }
}
