using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using ClosedXML.Excel;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Excel
{
    // ===== Modelo da linha (R4020) =====
    public sealed class Row4020
    {
        // Derivado da coluna B (8 primeiros dígitos de CnpjEstab)
        public string CnpjContrib { get; set; } = "";

        // Colunas fixas A..M
        public string PerApur { get; set; } = "";    // A(1)   -> yyyy-MM
        public string CnpjEstab { get; set; } = "";  // B(2)   CNPJ estabelecimento - raiz ou 14
        public string CnpjBenef { get; set; } = "";  // C(3)   CNPJ beneficiário PJ - 14
        public string NatRend { get; set; } = "";    // D(4)   Tabela 01 - 5 dígitos
        public string IndJud { get; set; } = "N";   // E(5)   S = pagamento judicial; N (default)
        public string DtFg { get; set; } = "";       // F(6)   -> yyyy-MM-dd
        public string VlrRend { get; set; } = "";    // G(7)   Valor Bruto
        public string VlrBaseRet { get; set; } = ""; // H(8)   Base IRRF - opcional
        public string VlrIrrf { get; set; } = "";    // I(9)   IRRF - se >0 envia
        public string VlrBaseCsrf { get; set; } = "";// J(10)  Base CSRF agregada - opcional
        public string VlrRetCsrf { get; set; } = ""; // K(11)  Retenção CSRF agregada - opcional
        public string NrRecibo { get; set; } = "";   // L(12)  Recibo — preenchido após envio aceito
        public string Acao { get; set; } = "";       // M(13)  ENVIAR | ALTERAR | EXCLUIR

        // Grupo sempre vazio — não há coluna de DARF nesta planilha
        public string Grupo { get; set; } = "";

        // Número da linha na planilha Excel (1-based), preenchido pelo loader
        public int RowNumber { get; set; }
    }

    public static class ExcelReader4020
    {
        // Valores canônicos aceitos na coluna Ação (L)
        public const string ACAO_ENVIAR  = "ENVIAR";   // indRetif=1 — envio original obrigatório
        public const string ACAO_ALTERAR = "ALTERAR";  // indRetif=2 — retificação
        public const string ACAO_EXCLUIR = "EXCLUIR";  // gera R-9000

        public static List<Row4020> Load(string excelPath, string sheet, IAppLogger? log = null)
        {
            using var fs = System.IO.File.OpenRead(excelPath);
            using var wb = new XLWorkbook(fs);

            var ws = FindWorksheet(wb, sheet) ?? throw new ArgumentException($"Aba '{sheet}' não encontrada.");
            var list = new List<Row4020>();

            // ===== Dados começam na linha 2 =====
            foreach (var row in ws.RowsUsed().Where(r => r.RowNumber() >= 2))
            {
                int rnum = row.RowNumber();

                // Helpers
                string GS(int col) => ParseUtil.CleanInvisibles(row.Cell(col).GetString() ?? "").Trim();
                string DIG(int col) => ParseUtil.OnlyDigits(GS(col));

                // ── Fix centavos ────────────────────────────────────────────────────────
                // TryGetValue<double> lê o valor numérico bruto da célula, evitando que
                // GetString() retorne representação de ponto-flutuante com muitas casas
                // decimais (ex: "375.5049999...") que diferiria do valor exibido no Excel.
                string ReadMoney(int col)
                {
                    var cell = row.Cell(col);
                    if (cell.TryGetValue<double>(out var d))
                    {
                        var dec = Math.Round((decimal)d, 2, MidpointRounding.AwayFromZero);
                        return dec.ToString("0.00", new CultureInfo("pt-BR"));
                    }
                    return ParseUtil.CleanInvisibles(cell.GetString()?.Trim() ?? "");
                }

                string ReadPerApur(int col)
                {
                    if (row.Cell(col).TryGetValue<DateTime>(out var dt)) return dt.ToString("yyyy-MM");
                    return ParseUtil.ToYearMonth(GS(col));
                }

                string ReadDateYMD(int col)
                {
                    if (row.Cell(col).TryGetValue<DateTime>(out var dt)) return dt.ToString("yyyy-MM-dd");
                    var s = GS(col);
                    if (string.IsNullOrWhiteSpace(s)) return "";
                    try { return ParseUtil.ParseDate(s).ToString("yyyy-MM-dd"); }
                    catch { return s; }
                }

                string ReadNatRend5(int col)
                {
                    var d = ParseUtil.OnlyDigits(GS(col));
                    if (d.Length > 5) d = d[..5];
                    return d;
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

                var r = new Row4020
                {
                    PerApur      = ReadPerApur(1),   // A(1)
                    CnpjEstab    = DIG(2),           // B(2)
                    CnpjBenef    = DIG(3),           // C(3)
                    NatRend      = ReadNatRend5(4),  // D(4)
                    IndJud       = GS(5).ToUpperInvariant() switch { "S" => "S", _ => "N" }, // E(5)
                    DtFg         = ReadDateYMD(6),   // F(6)
                    VlrRend      = ReadMoney(7),     // G(7)  — valor bruto
                    VlrBaseRet   = ReadMoney(8),     // H(8)  — base IRRF (opcional; coluna H vazia na planilha padrão)
                    VlrIrrf      = ReadMoney(9),     // I(9)  — IRRF
                    VlrBaseCsrf  = ReadMoney(10),    // J(10) — base CSRF agregada
                    VlrRetCsrf   = ReadMoney(11),    // K(11) — retenção CSRF agregada
                    NrRecibo     = GS(12),           // L(12)
                    Acao         = acaoNorm,         // M(13) — normalizado acima
                    Grupo        = "",
                    RowNumber    = rnum
                };

                // CNPJ base do contribuinte (8 primeiros do estabelecimento)
                if (!string.IsNullOrWhiteSpace(r.CnpjEstab))
                    r.CnpjContrib = r.CnpjEstab.Length >= 8 ? r.CnpjEstab[..8] : r.CnpjEstab;

                // Ignora linha totalmente vazia
                bool empty =
                    string.IsNullOrWhiteSpace(r.PerApur) &&
                    string.IsNullOrWhiteSpace(r.CnpjEstab) &&
                    string.IsNullOrWhiteSpace(r.CnpjBenef) &&
                    string.IsNullOrWhiteSpace(r.VlrRend) &&
                    string.IsNullOrWhiteSpace(r.DtFg);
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

                // Avisos leves
                if (!string.IsNullOrWhiteSpace(r.PerApur) && (r.PerApur.Length != 7 || r.PerApur[4] != '-'))
                    log?.Warn($"R4020 R{rnum}: perApur '{r.PerApur}' deveria ser YYYY-MM.");
                if (!string.IsNullOrWhiteSpace(r.NatRend) && r.NatRend.Length != 5)
                    log?.Warn($"R4020 R{rnum}: natRend '{r.NatRend}' deve ter 5 dígitos (Tabela 01).");

                log?.Debug($"R4020 R{rnum}: estab={r.CnpjEstab} benef={r.CnpjBenef} nat={r.NatRend} dtFG={r.DtFg} " +
                           $"bruto={r.VlrRend} irrf={r.VlrIrrf} csrfBase={r.VlrBaseCsrf} csrfRet={r.VlrRetCsrf} " +
                           $"recibo={r.NrRecibo} acao={r.Acao}");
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

        private static IXLWorksheet? FindWorksheet(XLWorkbook wb, string wanted)
        {
            string Norm(string x) => new string((x ?? "").Where(c => !char.IsWhiteSpace(c) && c != '-' && c != '_').ToArray());

            var ws = wb.Worksheet("R-4020");
            if (ws != null) return ws;

            ws = wb.Worksheet(wanted);
            if (ws != null) return ws;

            var wn = Norm(wanted);
            return wb.Worksheets.FirstOrDefault(s =>
                string.Equals(Norm(s.Name), wn, StringComparison.OrdinalIgnoreCase));
        }
    }
}
