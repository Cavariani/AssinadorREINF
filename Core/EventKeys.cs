using System;
using REINFSignerPedroV2.Excel;

namespace REINFSignerPedroV2.Core
{
    public static class EventKeys
    {
        // Normalizadores locais curtos
        private static string Dig(string s) => ParseUtil.OnlyDigits(s ?? "");
        private static string YM(string s) => ParseUtil.ToYearMonth(s ?? "");
        private static string D(string s)
        {
            try { return ParseUtil.ParseDate(s ?? "").ToString("yyyy-MM-dd"); }
            catch { return s?.Trim() ?? ""; }
        }

        // R-4010
        public static string Key4010(Row4010 r)
        {
            var contrib = Dig(r.CnpjContrib);
            var per = YM(r.PerApur);
            var estab = Dig(r.CnpjEstab);
            var benef = Dig(r.CpfBenef);
            var dtfg = D(r.DtFg);
            var nat = Dig(r.NatRend);
            var bruto = ParseUtil.MoneyToBR(r.VlrRend, 2);

            return $"R4010|{contrib}|{per}|{estab}|{benef}|{dtfg}|{nat}|{bruto}";
        }


        // R-4020: inclui o "Grupo/DARF/Guia" na chave
        public static string Key4020(Row4020 r)
        {
            var contrib = Dig(r.CnpjContrib);
            var per = YM(r.PerApur);
            var estab = Dig(r.CnpjEstab);
            var benef = Dig(r.CnpjBenef);
            var dtfg = D(r.DtFg);
            var nat = Dig(r.NatRend);
            var bruto = ParseUtil.MoneyToBR(r.VlrRend, 2);

            // Normalização robusta do grupo/DARF:
            // 1) tenta usar só dígitos; 2) se não houver dígitos, usa o texto limpo; 3) remove pipe pra não quebrar a chave
            var rawGrupo = (r.Grupo ?? "").Trim();
            var gdig = ParseUtil.OnlyDigits(rawGrupo);
            var grupo = string.IsNullOrEmpty(gdig) ? rawGrupo.Replace("|", "/") : gdig;

            return $"R4020|{contrib}|{per}|{estab}|{benef}|{dtfg}|{nat}|{bruto}|{grupo}";
        }


        // R-2010
        public static string Key2010(Row2010 r)
        {
            var contrib = Dig(r.CnpjContrib);
            var per = YM(r.PerApur);
            var estab = Dig(r.CnpjEstabTom);
            var prest = Dig(r.CnpjPrestador);
            var serie = (r.SerieNF ?? "").Trim();
            var nf = (r.NumNF ?? "").Trim();
            var dtem = D(r.DtEmissaoNF);
            var tpServ = Dig(r.TpServ);
            var bruto = ParseUtil.MoneyToBR(r.VlrBrutoNF, 2);

            return $"R2010|{contrib}|{per}|{estab}|{prest}|{serie}|{nf}|{dtem}|{tpServ}|{bruto}";
        }

        // R-1000
        public static string KeyR1000(RowR1000 r)
        {
            var cnpj = Dig(r.CNPJ);
            var ini = YM(r.IniValid);
            return $"R1000|{cnpj}|{ini}";
        }
    }
}
