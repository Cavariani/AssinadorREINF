using System;
using System.Globalization;
using System.Linq;
using System.Xml;
using REINFSignerPedroV2.Core;
using System.Collections.Generic;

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
        private static readonly CultureInfo PtBR = new("pt-BR");

        private static string MoneyBR(string? v)
        {
            if (string.IsNullOrWhiteSpace(v)) return "0,00";
            var s = v.Trim().Replace(".", ",");
            if (!decimal.TryParse(s, NumberStyles.Any, PtBR, out var d))
                d = 0m;
            return d.ToString("0.00", PtBR);
        }



        private static decimal MoneyToDecimal(string? v)
        {
            if (string.IsNullOrWhiteSpace(v)) return 0m;
            var s = v.Trim();
            // se vier com ponto como separador decimal, tenta adaptar
            if (s.IndexOf(',') < 0 && s.LastIndexOf('.') > s.Length - 4)
                s = s.Replace(".", ",");
            if (!decimal.TryParse(s, NumberStyles.Any, PtBR, out var d))
                d = 0m;
            return d;
        }

        private static bool IsPos(string? v) => MoneyToDecimal(MoneyBR(v)) > 0m;

        private static void AppendText(XmlElement parent, string name, string value, string ns)
        {
            var el = parent.OwnerDocument!.CreateElement(name, ns);
            el.InnerText = value ?? "";
            parent.AppendChild(el);
        }

        // Validação simples de CNPJ (dígitos verificadores)
        private static bool IsValidCnpjLocal(string cnpjDigits14)
        {
            if (string.IsNullOrWhiteSpace(cnpjDigits14) || cnpjDigits14.Length != 14) return false;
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
        /// Build simples (1 linha -> 1 evento com 1 idePgto e 1 infoPgto).
        /// Mantido por compat, mas agora chamamos o agrupado.
        /// </summary>
        public static Built4020 Build(REINFSignerPedroV2.Excel.Row4020 r, byte tpAmb = 2)
            => BuildGrouped(new List<REINFSignerPedroV2.Excel.Row4020> { r }, tpAmb);

        /// <summary>
        /// Monta UM evento R-4020 (v2_01_02) com múltiplas linhas do mesmo (perApur, CNPJ Estab, CNPJ Benef).
        /// Dentro do evento: 1 idePgto por natRend e 1 infoPgto por linha.
        ///   indRetif = 1  →  inclusão original (default)
        ///   indRetif = 2  →  retificação; nrRecibo obrigatório
        /// </summary>
        public static Built4020 BuildGrouped(
            List<REINFSignerPedroV2.Excel.Row4020> linhas,
            byte tpAmb = 2,
            byte indRetif = 1,
            string? nrRecibo = null)
        {
            if (linhas == null || linhas.Count == 0)
                throw new ArgumentException("Nenhuma linha informada para o R-4020.");

            if (indRetif == 2 && string.IsNullOrWhiteSpace(nrRecibo))
                throw new ArgumentException(
                    "nrRecibo é obrigatório para retificação (indRetif=2). " +
                    "Verifique se a coluna NrRecibo da planilha está preenchida.",
                    nameof(nrRecibo));

            if (indRetif != 1 && indRetif != 2)
                throw new ArgumentException(
                    $"indRetif deve ser 1 ou 2. Recebido: {indRetif}", nameof(indRetif));

            var r0 = linhas[0];

            // ===== Cabeçalho: validações e normalizações que DEVEM ser comuns ao grupo =====
            var perApur = ParseUtil.ToYearMonth(ParseUtil.CleanInvisibles(r0.PerApur));
            if (string.IsNullOrWhiteSpace(perApur) || perApur.Length != 7 || perApur[4] != '-')
                throw new ArgumentException("perApur inválido (esperado YYYY-MM).", nameof(r0.PerApur));
            perApur = perApur.Trim().Replace('\u00A0', ' ').Replace("\u200B", "");

            // Estabelecimento e contribuinte
            var cnpjEstab = ParseUtil.OnlyDigits(r0.CnpjEstab);
            if (!(cnpjEstab.Length == 8 || cnpjEstab.Length == 14))
                throw new ArgumentException("CnpjEstab inválido (8 ou 14 dígitos).", nameof(r0.CnpjEstab));
            if (cnpjEstab.Length == 14 && !IsValidCnpjLocal(cnpjEstab))
                throw new ArgumentException("CnpjEstab inválido (dígitos verificadores).", nameof(r0.CnpjEstab));

            // contrib: 8 dígitos base (ou 14)
            var cnpjContrib = ParseUtil.OnlyDigits(r0.CnpjContrib);
            if (!(cnpjContrib.Length == 8 || cnpjContrib.Length == 14))
                throw new ArgumentException("CnpjContrib inválido (8 ou 14 dígitos).", nameof(r0.CnpjContrib));

            // Beneficiário PJ
            var cnpjBenef = ParseUtil.OnlyDigits(r0.CnpjBenef);
            if (cnpjBenef.Length != 14 || !IsValidCnpjLocal(cnpjBenef))
                throw new ArgumentException("CnpjBenef inválido (14 dígitos com DV).", nameof(r0.CnpjBenef));

            // Garante que todo mundo compartilha o mesmo per/estab/benef no grupo recebido
            foreach (var r in linhas)
            {
                var p = ParseUtil.ToYearMonth(ParseUtil.CleanInvisibles(r.PerApur));
                if (!string.Equals(p, perApur, StringComparison.Ordinal))
                    throw new ArgumentException("Todas as linhas do evento R-4020 devem ter o mesmo perApur.");

                var est = ParseUtil.OnlyDigits(r.CnpjEstab);
                if (!string.Equals(est, cnpjEstab, StringComparison.Ordinal))
                    throw new ArgumentException("Todas as linhas do evento R-4020 devem compartilhar o mesmo CnpjEstab.");

                var ben = ParseUtil.OnlyDigits(r.CnpjBenef);
                if (!string.Equals(ben, cnpjBenef, StringComparison.Ordinal))
                    throw new ArgumentException("Todas as linhas do evento R-4020 devem compartilhar o mesmo CnpjBenef.");
            }

            // ===== Montagem do XML conforme XSD =====
            const string ns = "http://www.reinf.esocial.gov.br/schemas/evt4020PagtoBeneficiarioPJ/v2_01_02";
            var doc = new XmlDocument { PreserveWhitespace = true };

            var reinf = doc.CreateElement("Reinf", ns);
            doc.AppendChild(reinf);

            string id = EventIdGenerator.Generate(1, cnpjContrib); // 1=CNPJ
            var evt = doc.CreateElement("evtRetPJ", ns);
            evt.SetAttribute("id", id); // atributo 'id' minúsculo
            reinf.AppendChild(evt);

            // ideEvento
            var ideEvento = doc.CreateElement("ideEvento", ns);
            evt.AppendChild(ideEvento);
            AppendText(ideEvento, "indRetif", indRetif.ToString(), ns);
            if (indRetif == 2)
                AppendText(ideEvento, "nrRecibo", nrRecibo!.Trim(), ns);
            AppendText(ideEvento, "perApur", perApur, ns);
            AppendText(ideEvento, "tpAmb", tpAmb.ToString(), ns);
            AppendText(ideEvento, "procEmi", "1", ns);
            AppendText(ideEvento, "verProc", "ReinfSigner/2.0", ns);

            // ideContri
            var ideContri = doc.CreateElement("ideContri", ns);
            evt.AppendChild(ideContri);
            AppendText(ideContri, "tpInsc", "1", ns);                // 1=CNPJ
            AppendText(ideContri, "nrInsc", cnpjContrib, ns);        // 8 (raiz) ou 14

            // ideEstab
            var ideEstab = doc.CreateElement("ideEstab", ns);
            evt.AppendChild(ideEstab);
            AppendText(ideEstab, "tpInscEstab", "1", ns);            // 1 = CNPJ
            AppendText(ideEstab, "nrInscEstab", cnpjEstab, ns);      // 8 ou 14

            // ideBenef (PJ)
            var ideBenefEl = doc.CreateElement("ideBenef", ns);
            ideEstab.AppendChild(ideBenefEl);
            AppendText(ideBenefEl, "cnpjBenef", cnpjBenef, ns);

            // === Subagrupamento por natRend -> 1 idePgto por nat ===
            var gruposNat = linhas.GroupBy(x => ParseUtil.OnlyDigits(x.NatRend));

            foreach (var g in gruposNat)
            {
                var natRend = g.Key;
                if (natRend.Length != 5)
                    throw new ArgumentException($"natRend inválido '{natRend}' (esperado 5 dígitos Tabela 01).");

                var idePgto = doc.CreateElement("idePgto", ns);
                ideBenefEl.AppendChild(idePgto);
                AppendText(idePgto, "natRend", natRend, ns);

                // === Cada linha vira um infoPgto ===
                foreach (var r in g)
                {
                    // dtFG (mesmo mês/ano de perApur)
                    var dtFgDt = ParseUtil.ParseDate(ParseUtil.CleanInvisibles(r.DtFg));
                    var dtFgStr = dtFgDt.ToString("yyyy-MM-dd");
                    if (!perApur.Equals($"{dtFgDt:yyyy-MM}", StringComparison.Ordinal))
                        throw new ArgumentException($"dtFG ({dtFgStr}) deve estar no mesmo mês/ano de perApur ({perApur}).", nameof(r.DtFg));

                    var infoPgto = doc.CreateElement("infoPgto", ns);
                    idePgto.AppendChild(infoPgto);
                    AppendText(infoPgto, "dtFG", dtFgStr, ns);
                    AppendText(infoPgto, "vlrBruto", MoneyBR(r.VlrRend), ns);
                    AppendText(infoPgto, "indJud", string.IsNullOrWhiteSpace(ParseUtil.MapSNOrNull(r.IndJud)) ? "N" : ParseUtil.MapSNOrNull(r.IndJud)!, ns);

                    // ---- retencoes: inclui apenas o que for > 0 ----
                    bool hasRet =
                        IsPos(r.VlrBaseRet) || IsPos(r.VlrIrrf) ||
                        IsPos(r.VlrBaseCsrf) || IsPos(r.VlrRetCsrf);

                    if (hasRet)
                    {
                        var retencoes = doc.CreateElement("retencoes", ns);
                        infoPgto.AppendChild(retencoes);

                        // IR (base e valor)
                        if (IsPos(r.VlrBaseRet))
                            AppendText(retencoes, "vlrBaseIR", MoneyBR(r.VlrBaseRet), ns);

                        if (IsPos(r.VlrIrrf))
                            AppendText(retencoes, "vlrIR", MoneyBR(r.VlrIrrf), ns);

                        // Agregada (base e valor)
                        if (IsPos(r.VlrBaseCsrf))
                            AppendText(retencoes, "vlrBaseAgreg", MoneyBR(r.VlrBaseCsrf), ns);

                        if (IsPos(r.VlrRetCsrf))
                            AppendText(retencoes, "vlrAgreg", MoneyBR(r.VlrRetCsrf), ns);
                    }
                }
            }

            return new Built4020(
                Reinf: doc.OuterXml,
                Id: id,
                TpInsc: 1,
                NrInsc: cnpjContrib,
                PerApur: perApur
            );
        }

        // ════════════════════════════════════════════════════════════════════════
        //  BuildR9000 — evento de exclusão (R-9000) para R-4020
        // ════════════════════════════════════════════════════════════════════════

        /// <summary>
        /// Gera o XML do R-9000 para excluir um evento R-4020 já enviado.
        /// O XML é montado como string sem indentação — crítico para a assinatura.
        /// </summary>
        public static (string Xml, string Id) BuildR9000(
            string cnpjContrib,
            string nrRecEvt,
            string perApur,
            byte tpAmb = 2)
        {
            if (string.IsNullOrWhiteSpace(nrRecEvt))
                throw new ArgumentException(
                    "nrRecEvt (recibo do evento original) é obrigatório para exclusão R-9000. " +
                    "Verifique se a coluna NrRecibo da planilha está preenchida.",
                    nameof(nrRecEvt));

            cnpjContrib = ParseUtil.OnlyDigits(cnpjContrib);
            if (!(cnpjContrib.Length == 8 || cnpjContrib.Length == 14))
                throw new ArgumentException(
                    $"cnpjContrib inválido para R-9000 (esperado 8 ou 14 dígitos). Lido: '{cnpjContrib}'",
                    nameof(cnpjContrib));

            perApur = (perApur ?? "").Trim();
            if (perApur.Length != 7 || perApur[4] != '-')
                throw new ArgumentException(
                    $"perApur inválido para R-9000 (esperado YYYY-MM). Lido: '{perApur}'",
                    nameof(perApur));

            var nrInscContri = cnpjContrib.Length == 14 ? cnpjContrib[..8] : cnpjContrib;
            string id = EventIdGenerator.Generate(1, nrInscContri);

            var xml = $"<?xml version=\"1.0\" encoding=\"UTF-8\"?>" +
          $"<Reinf xmlns=\"http://www.reinf.esocial.gov.br/schemas/evtExclusao/v2_01_02\">" +
          $"<evtExclusao id=\"{id}\">" +
          $"<ideEvento>" +
          $"<tpAmb>{tpAmb}</tpAmb>" +
          $"<procEmi>1</procEmi>" +
          $"<verProc>ReinfSigner/2.0</verProc>" +
          $"</ideEvento>" +
          $"<ideContri>" +
          $"<tpInsc>1</tpInsc>" +
          $"<nrInsc>{nrInscContri}</nrInsc>" +
          $"</ideContri>" +
          $"<infoExclusao>" +
          $"<tpEvento>R-4020</tpEvento>" +
          $"<nrRecEvt>{System.Security.SecurityElement.Escape(nrRecEvt.Trim())}</nrRecEvt>" +
          $"<perApur>{perApur}</perApur>" +
          $"</infoExclusao>" +
          $"</evtExclusao>" +
          $"</Reinf>";

            return (xml, id);
        }
    }
}
