using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using ClosedXML.Excel;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Excel
{
    // ===== Modelo da linha (R-1000) =====
    public sealed class RowR1000
    {
        // Originais (obrigatórios)
        public string Cnpj { get; set; } = "";      // A: 8 ou 14 dígitos (base ou completo)
        public string IniValid { get; set; } = "";  // B: YYYY-MM
        public string NmCtt { get; set; } = "";     // C: nome do contato
        public string CpfCtt { get; set; } = "";    // D: 11 dígitos
        public string FoneFixo { get; set; } = "";  // E: só dígitos (opcional)
        public string Email { get; set; } = "";     // F: e-mail do contato

        // Novos (opcionais) — se vazios, o Builder usa defaults:
        public string FoneCel { get; set; } = "";           // G
        public string ClassTrib { get; set; } = "";         // H (default 99)
        public string IndEscrituracao { get; set; } = "";   // I (default 1)
        public string IndDesoneracao { get; set; } = "";    // J (default 0)
        public string IndAcordoIsenMulta { get; set; } = "";// K (default 0)
        public string IndSitPJ { get; set; } = "";          // L (default 0)

        // SoftHouse (opcional)
        public string CnpjSoftHouse { get; set; } = "";     // M
        public string RazaoSoftHouse { get; set; } = "";    // N
        public string NomeContSoft { get; set; } = "";      // O
        public string TelefoneSoft { get; set; } = "";      // P (só dígitos)
        public string EmailSoft { get; set; } = "";         // Q

        // Aliases para casar com o Form1 (compat)
        public string CNPJ { get => Cnpj; set => Cnpj = value; }
        public string NomeContato { get => NmCtt; set => NmCtt = value; }
        public string CpfContato { get => CpfCtt; set => CpfCtt = value; }
        public string FoneContato { get => FoneFixo; set => FoneFixo = value; }
        public string EmailContato { get => Email; set => Email = value; }
    }

    public static class ExcelReaderR1000
    {
        /// <summary>
        /// Lê a aba do R-1000.
        /// Colunas:
        /// A=Cnpj (8 ou 14), B=IniValid (YYYY-MM), C=NmCtt, D=CpfCtt, E=FoneFixo, F=Email,
        /// G=FoneCel (opcional), H=ClassTrib, I=IndEscrituracao, J=IndDesoneracao, K=IndAcordoIsenMulta, L=IndSitPJ,
        /// M=CnpjSoftHouse, N=RazaoSoftHouse, O=NomeContSoft, P=TelefoneSoft, Q=EmailSoft (todos opcionais)
        /// </summary>
        public static List<RowR1000> Load(string excelPath, string sheet, IAppLogger? log = null)
        {
            using var fs = System.IO.File.OpenRead(excelPath);
            using var wb = new XLWorkbook(fs);

            var ws = FindWorksheet(wb, sheet) ?? throw new ArgumentException($"Aba '{sheet}' não encontrada.");
            var list = new List<RowR1000>();

            int rowNum = 0;
            foreach (var row in ws.RowsUsed())
            {
                rowNum++;
                if (rowNum == 1) continue; // cabeçalho

                string Get(string col) => ParseUtil.CleanInvisibles(row.Cell(col).GetString());

                var r = new RowR1000
                {
                    Cnpj = ParseUtil.OnlyDigits(Get("A")),
                    IniValid = ParseUtil.NormalizeYearMonth(Get("B")),
                    NmCtt = Get("C"),
                    CpfCtt = ParseUtil.OnlyDigits(Get("D")),
                    FoneFixo = ParseUtil.OnlyDigits(Get("E")),
                    Email = Get("F"),

                    FoneCel = ParseUtil.OnlyDigits(Get("G")),
                    ClassTrib = ParseUtil.OnlyDigits(Get("H")),
                    IndEscrituracao = ParseUtil.OnlyDigits(Get("I")),
                    IndDesoneracao = ParseUtil.OnlyDigits(Get("J")),
                    IndAcordoIsenMulta = ParseUtil.OnlyDigits(Get("K")),
                    IndSitPJ = ParseUtil.OnlyDigits(Get("L")),

                    CnpjSoftHouse = ParseUtil.OnlyDigits(Get("M")),
                    RazaoSoftHouse = Get("N"),
                    NomeContSoft = Get("O"),
                    TelefoneSoft = ParseUtil.OnlyDigits(Get("P")),
                    EmailSoft = Get("Q"),
                };

                // ignora linha totalmente vazia
                bool allEmpty =
                    string.IsNullOrWhiteSpace(r.Cnpj) &&
                    string.IsNullOrWhiteSpace(r.IniValid) &&
                    string.IsNullOrWhiteSpace(r.NmCtt) &&
                    string.IsNullOrWhiteSpace(r.CpfCtt) &&
                    string.IsNullOrWhiteSpace(r.FoneFixo) &&
                    string.IsNullOrWhiteSpace(r.Email);
                if (allEmpty) continue;

                // validações básicas (não bloqueiam a planilha inteira; apenas avisam e pulam a linha com erro)
                var errs = new List<string>();
                if (!(r.Cnpj.Length == 8 || r.Cnpj.Length == 14))
                    errs.Add("CNPJ deve ter 8 ou 14 dígitos");
                if (r.Cnpj.Length == 14 && !ParseUtil.IsValidCnpj(r.Cnpj))
                    errs.Add("CNPJ inválido (DV)");

                if (!string.IsNullOrWhiteSpace(r.CpfCtt))
                {
                    if (r.CpfCtt.Length != 11 || !ParseUtil.IsValidCpf(r.CpfCtt))
                        errs.Add("CPF do contato inválido (11 dígitos com DV)");
                }

                if (string.IsNullOrWhiteSpace(r.IniValid) || r.IniValid.Length != 7 || r.IniValid[4] != '-')
                    errs.Add("iniValid inválido (esperado YYYY-MM)");

                if (errs.Count > 0)
                {
                    log?.Warn($"R1000 linha {row.RowNumber()}: descartada — {string.Join("; ", errs)}");
                    continue;
                }

                log?.Debug($"R1000 linha {row.RowNumber()}: cnpj={r.Cnpj} iniValid={r.IniValid} nmCtt={r.NmCtt}");
                list.Add(r);
            }

            return list;
        }

        private static IXLWorksheet? FindWorksheet(XLWorkbook wb, string wanted)
        {
            if (string.IsNullOrWhiteSpace(wanted))
                return wb.Worksheets.FirstOrDefault();

            var ws = wb.Worksheets.FirstOrDefault(s =>
                string.Equals(s.Name, wanted, StringComparison.OrdinalIgnoreCase));
            if (ws != null) return ws;

            string Norm(string x) => new string((x ?? "").Where(c => !char.IsWhiteSpace(c) && c != '-' && c != '_').ToArray());
            var wn = Norm(wanted);

            ws = wb.Worksheets.FirstOrDefault(s =>
                string.Equals(Norm(s.Name), wn, StringComparison.OrdinalIgnoreCase));
            if (ws != null) return ws;

            ws = wb.Worksheets.FirstOrDefault(s =>
                Norm(s.Name).IndexOf(wn, StringComparison.OrdinalIgnoreCase) >= 0);

            return ws;
        }
    }
}
