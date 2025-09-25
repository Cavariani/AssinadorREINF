using System;
using System.Globalization;
using System.Text;
using System.Xml;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Xml
{
    public static class XmlBuilder4020
    {
        public readonly record struct Built4020(
            string Reinf,   // XML pronto
            string Id,
            byte TpInsc,
            string NrInsc,
            string PerApur
        );

        public static string Serialize(string reinfXml) => reinfXml;

        // ---- helpers ----
        private static string MoneyBR(string? v)
        {
            if (string.IsNullOrWhiteSpace(v)) return "0,00";
            var s = v.Trim().Replace(".", ",");
            if (!decimal.TryParse(s, NumberStyles.Any, new CultureInfo("pt-BR"), out var d))
                d = 0m;
            return d.ToString("0.00", new CultureInfo("pt-BR"));
        }

        private static void AppendText(XmlElement parent, string name, string value, string ns)
        {
            var el = parent.OwnerDocument!.CreateElement(name, ns);
            el.InnerText = value ?? "";
            parent.AppendChild(el);
        }

        // Validação simples de CNPJ (dígitos verificadores)
        private static bool IsValidCnpj(string cnpjDigits14)
        {
            if (string.IsNullOrWhiteSpace(cnpjDigits14) || cnpjDigits14.Length != 14) return false;
            // rejeita sequências iguais
            bool allEqual = true;
            for (int i = 1; i < 14; i++)
                if (cnpjDigits14[i] != cnpjDigits14[0]) { allEqual = false; break; }
            if (allEqual) return false;

            int[] mult1 = { 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2 };
            int[] mult2 = { 6, 5, 4, 3, 2, 9, 8, 7, 6, 5, 4, 3, 2 };

            int soma = 0;
            for (int i = 0; i < 12; i++) soma += (cnpjDigits14[i] - '0') * mult1[i];
            int resto = soma % 11;
            int dv1 = (resto < 2) ? 0 : 11 - resto;

            soma = 0;
            for (int i = 0; i < 13; i++) soma += (cnpjDigits14[i] - '0') * mult2[i];
            resto = soma % 11;
            int dv2 = (resto < 2) ? 0 : 11 - resto;

            return (cnpjDigits14[12] - '0') == dv1 && (cnpjDigits14[13] - '0') == dv2;
        }

        /// <summary>
        /// Monta o R-4020 mínimo (v2_01_02) em string XML.
        /// tpAmb: 1=Produção, 2=Homologação
        /// </summary>
        public static Built4020 Build(REINFSignerPedroV2.Excel.Row4020 r, byte tpAmb = 2)
        {
            // ===== Normalizações/validações =====
            var cnpjContrib = ParseUtil.OnlyDigits(r.CnpjContrib);
            if (!(cnpjContrib.Length == 8 || cnpjContrib.Length == 14))
                throw new ArgumentException("CnpjContrib inválido (8 ou 14 dígitos).", nameof(r.CnpjContrib));

            var perApur = ParseUtil.ToYearMonth(r.PerApur); // esperado YYYY-MM
            if (string.IsNullOrWhiteSpace(perApur) || perApur.Length != 7 || perApur[4] != '-')
                throw new ArgumentException("perApur inválido (esperado YYYY-MM).", nameof(r.PerApur));

            var dtFgDt = ParseUtil.ParseDate(r.DtFg);       // DateTime
            var dtFgStr = dtFgDt.ToString("yyyy-MM-dd");

            // valida: dtFG deve estar no mesmo ano/mês do perApur (evita MS1240)
            if (!perApur.Equals($"{dtFgDt:yyyy-MM}", StringComparison.Ordinal))
                throw new ArgumentException($"dtFG ({dtFgStr}) deve estar no mesmo mês/ano de perApur ({perApur}).", nameof(r.DtFg));

            // Estabelecimento (usa informado; se vazio, cai no CNPJ do contribuinte)
            var nrInscEstab = ParseUtil.OnlyDigits(string.IsNullOrWhiteSpace(r.CnpjEstab) ? cnpjContrib : r.CnpjEstab);
            byte tpInscEstab = (byte)(nrInscEstab.Length == 11 ? 2 : 1); // 1=CNPJ, 2=CPF

            // Beneficiário PJ
            var cnpjBenef = ParseUtil.OnlyDigits(r.CnpjBenef);
            if (cnpjBenef.Length != 14)
                throw new ArgumentException("CnpjBenef inválido (14 dígitos).", nameof(r.CnpjBenef));
            if (!IsValidCnpj(cnpjBenef))
                throw new ArgumentException("CnpjBenef inválido (dígitos verificadores).", nameof(r.CnpjBenef));

            // NatRend (Tabela 01): 5 dígitos
            var nat = ParseUtil.OnlyDigits(r.NatRend);
            if (nat.Length != 5)
                throw new ArgumentException("natRend inválido (esperado código de 5 dígitos).", nameof(r.NatRend));

            string id = EventIdGenerator.Generate(1, cnpjContrib); // 1=CNPJ

            // ===== Montagem do XML conforme XSD =====
            const string ns = "http://www.reinf.esocial.gov.br/schemas/evt4020PagtoBeneficiarioPJ/v2_01_02";
            var doc = new XmlDocument { PreserveWhitespace = true };

            var reinf = doc.CreateElement("Reinf", ns);
            doc.AppendChild(reinf);
    
            var evt = doc.CreateElement("evtRetPJ", ns);
            evt.SetAttribute("id", id); // atributo 'id' minúsculo
            reinf.AppendChild(evt);

            // ideEvento (ordem correta)
            var ideEvento = doc.CreateElement("ideEvento", ns);
            evt.AppendChild(ideEvento);
            AppendText(ideEvento, "indRetif", "1", ns);          // 1=original (se 2, enviar nrRecibo)
            AppendText(ideEvento, "perApur", perApur, ns);
            AppendText(ideEvento, "tpAmb", tpAmb.ToString(), ns);
            AppendText(ideEvento, "procEmi", "1", ns);
            AppendText(ideEvento, "verProc", "ReinfSigner/2.0", ns);

            // ideContri
            var ideContri = doc.CreateElement("ideContri", ns);
            evt.AppendChild(ideContri);
            AppendText(ideContri, "tpInsc", "1", ns);            // 1 = CNPJ
            AppendText(ideContri, "nrInsc", cnpjContrib, ns);    // base (8) ou 14

            // ideEstab
            var ideEstab = doc.CreateElement("ideEstab", ns);
            evt.AppendChild(ideEstab);
            AppendText(ideEstab, "tpInscEstab", tpInscEstab.ToString(), ns);
            AppendText(ideEstab, "nrInscEstab", nrInscEstab, ns);

            // ideBenef (PJ) – NÃO enviar nmBenef quando cnpjBenef estiver preenchido (regra MS1326)
            var ideBenef = doc.CreateElement("ideBenef", ns);
            ideEstab.AppendChild(ideBenef);
            AppendText(ideBenef, "cnpjBenef", cnpjBenef, ns);
            // Só envia nmBenef SE NÃO houver cnpjBenef (exclusivo).
            // Aqui sempre há cnpjBenef válido, então não enviaremos nome.

            // idePgto dentro de ideBenef
            var idePgto = doc.CreateElement("idePgto", ns);
            ideBenef.AppendChild(idePgto);
            AppendText(idePgto, "natRend", nat, ns);

            // infoPgto
            var infoPgto = doc.CreateElement("infoPgto", ns);
            idePgto.AppendChild(infoPgto);
            AppendText(infoPgto, "dtFG", dtFgStr, ns);
            AppendText(infoPgto, "vlrBruto", MoneyBR(r.VlrRend), ns);

            // IR dentro de <retencoes>
            var ir = (r.VlrIrrf ?? "").Trim();
            if (!string.IsNullOrEmpty(ir))
            {
                var retencoes = doc.CreateElement("retencoes", ns);
                infoPgto.AppendChild(retencoes);
                AppendText(retencoes, "vlrIR", MoneyBR(ir), ns);
            }

            return new Built4020(
                Reinf: doc.OuterXml,
                Id: id,
                TpInsc: 1,
                NrInsc: cnpjContrib,
                PerApur: perApur
            );
        }
    }
}
