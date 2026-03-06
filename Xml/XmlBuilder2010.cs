using System;
using System.Collections.Generic;
using System.Globalization;
using System.Linq;
using System.Xml;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Xml
{
    public static class XmlBuilder2010
    {
        public readonly record struct Built2010(
            string Reinf,   // XML pronto
            string Id,
            byte TpInsc,
            string NrInsc,
            string PerApur
        );

        public static string Serialize(string reinfXml) => reinfXml;

        // --------- Helpers ---------
        private static readonly CultureInfo PtBR = new CultureInfo("pt-BR");

        private static string MoneyBR(string? v)
        {
            if (string.IsNullOrWhiteSpace(v)) return "0,00";
            var s = v.Trim().Replace(".", ",");
            if (!decimal.TryParse(s, NumberStyles.Any, PtBR, out var d))
                d = 0m;
            return d.ToString("0.00", PtBR);
        }
        private static string MoneyBR(decimal v) => v.ToString("0.00", PtBR);

        private static decimal MoneyToDecimal(string v)
        {
            if (string.IsNullOrWhiteSpace(v)) return 0m;
            var s = v.Trim();
            if (s.IndexOf(',') < 0 && s.LastIndexOf('.') > s.Length - 4)
                s = s.Replace(".", ",");
            return decimal.TryParse(s, NumberStyles.Any, PtBR, out var d) ? d : 0m;
        }

        private static void AppendText(XmlElement parent, string name, string value, string ns)
        {
            var el = parent.OwnerDocument!.CreateElement(name, ns);
            el.InnerText = value ?? "";
            parent.AppendChild(el);
        }

        private static string CleanIndCprb(string? raw)
        {
            var s = (raw ?? "").Trim();
            if (s.StartsWith("1")) return "1";
            if (s.StartsWith("0")) return "0";
            if (s.Contains("1")) return "1";
            return "0";
        }

        private static decimal Round2(decimal v) => Math.Round(v, 2, MidpointRounding.AwayFromZero);

        // =========================================================
        // Build (1 linha = 1 NF)
        // =========================================================
        /// <summary>
        /// R-2010 mínimo (v2_01_02) — sem obra (indObra=0), prestador PJ, 1 NF, 1 tipo de serviço.
        /// tpAmb: 1=Produção, 2=Homologação
        /// </summary>
        public static Built2010 Build(REINFSignerPedroV2.Excel.Row2010 r, byte tpAmb = 2)
        {
            // ===== Normalizações / validações =====
            var cnpjContrib = ParseUtil.OnlyDigits(r.CnpjContrib);
            if (!(cnpjContrib.Length == 8 || cnpjContrib.Length == 14))
                throw new ArgumentException("CnpjContrib inválido (8 ou 14 dígitos).", nameof(r.CnpjContrib));
            if (cnpjContrib.Length == 14 && !ParseUtil.IsValidCnpj(cnpjContrib))
                throw new ArgumentException("CnpjContrib inválido (dígitos verificadores).", nameof(r.CnpjContrib));

            var perApur = ParseUtil.ToYearMonth(ParseUtil.CleanInvisibles(r.PerApur));
            if (string.IsNullOrWhiteSpace(perApur) || perApur.Length != 7 || perApur[4] != '-')
                throw new ArgumentException("perApur inválido (esperado YYYY-MM).", nameof(r.PerApur));
            perApur = perApur.Trim().Replace('\u00A0', ' ').Replace("\u200B", string.Empty);

            var indObra = (r.IndObra ?? "0").Trim();
            if (indObra != "0" && indObra != "1")
                throw new ArgumentException("indObra inválido (use 0=sem obra, 1=com obra).", nameof(r.IndObra));

            var cnpjEstabTom = ParseUtil.OnlyDigits(r.CnpjEstabTom);
            if (!(cnpjEstabTom.Length == 8 || cnpjEstabTom.Length == 14))
                throw new ArgumentException("CnpjEstabTom inválido (8 ou 14 dígitos).", nameof(r.CnpjEstabTom));
            if (cnpjEstabTom.Length == 14 && !ParseUtil.IsValidCnpj(cnpjEstabTom))
                throw new ArgumentException("CnpjEstabTom inválido (dígitos verificadores).", nameof(r.CnpjEstabTom));

            var cnpjPrest = ParseUtil.OnlyDigits(r.CnpjPrestador);
            if (cnpjPrest.Length != 14 || !ParseUtil.IsValidCnpj(cnpjPrest))
                throw new ArgumentException("CnpjPrestador inválido (14 dígitos com DV).", nameof(r.CnpjPrestador));

            var nf = (r.NumNF ?? "").Trim();
            if (string.IsNullOrWhiteSpace(nf))
                throw new ArgumentException("NumNF obrigatório.", nameof(r.NumNF));

            var dtEmissaoDt = ParseUtil.ParseDate(ParseUtil.CleanInvisibles(r.DtEmissaoNF));
            var dtEmissao = dtEmissaoDt.ToString("yyyy-MM-dd");

            int perYear = int.Parse(perApur.Substring(0, 4));
            int perMonth = int.Parse(perApur.Substring(5, 2));
            if (dtEmissaoDt.Year != perYear || dtEmissaoDt.Month != perMonth)
                throw new ArgumentException(
                    $"DtEmissaoNF ({dtEmissao}) deve estar no mesmo mês/ano de perApur ({perApur}).",
                    nameof(r.DtEmissaoNF)
                );

            // tpServico
            var tpServDigits = ParseUtil.OnlyDigits(r.TpServ);
            if (string.IsNullOrWhiteSpace(tpServDigits))
                throw new ArgumentException("TpServ obrigatório (código da Tabela 06).", nameof(r.TpServ));
            if (tpServDigits.Length != 9)
                throw new ArgumentException($"TpServ inválido '{tpServDigits}' (esperado 9 dígitos da Tabela 06).", nameof(r.TpServ));
            if (tpServDigits == "000000000")
                throw new ArgumentException("TpServ inválido: não pode ser '000000000'.", nameof(r.TpServ));

            // valores
            var vlrBrutoNF = MoneyBR(r.VlrBrutoNF);
            var vlrBaseRet = MoneyBR(r.VlrBaseRet);

            // indCPRB (deriva alíquota)
            var indCPRB = CleanIndCprb(r.IndCPRB);
            var aliquota = (indCPRB == "1") ? 0.035m : 0.11m;
            var retCalc = Round2(MoneyToDecimal(vlrBaseRet) * aliquota);

            string id = EventIdGenerator.Generate(1, cnpjContrib); // 1=CNPJ
            const string ns = "http://www.reinf.esocial.gov.br/schemas/evtTomadorServicos/v2_01_02";

            // ===== Montagem do XML =====
            var doc = new XmlDocument { PreserveWhitespace = true };

            var reinf = doc.CreateElement("Reinf", ns);
            doc.AppendChild(reinf);

            var evt = doc.CreateElement("evtServTom", ns);
            evt.SetAttribute("id", id);
            reinf.AppendChild(evt);

            // ideEvento
            var ideEvento = doc.CreateElement("ideEvento", ns);
            evt.AppendChild(ideEvento);
            AppendText(ideEvento, "indRetif", "1", ns);           // 1=original
            AppendText(ideEvento, "perApur", perApur, ns);
            AppendText(ideEvento, "tpAmb", tpAmb.ToString(), ns); // 1=prod, 2=hom
            AppendText(ideEvento, "procEmi", "1", ns);
            AppendText(ideEvento, "verProc", "ReinfSigner/2.0", ns);

            // ideContri
            var ideContri = doc.CreateElement("ideContri", ns);
            evt.AppendChild(ideContri);
            AppendText(ideContri, "tpInsc", "1", ns);             // 1=CNPJ
            AppendText(ideContri, "nrInsc", cnpjContrib, ns);

            // infoServTom
            var infoServTom = doc.CreateElement("infoServTom", ns);
            evt.AppendChild(infoServTom);

            var ideEstabObra = doc.CreateElement("ideEstabObra", ns);
            infoServTom.AppendChild(ideEstabObra);

            AppendText(ideEstabObra, "tpInscEstab", "1", ns);     // 1=CNPJ
            AppendText(ideEstabObra, "nrInscEstab", cnpjEstabTom, ns);
            AppendText(ideEstabObra, "indObra", indObra, ns);

            var idePrestServ = doc.CreateElement("idePrestServ", ns);
            ideEstabObra.AppendChild(idePrestServ);

            // ordem: cnpjPrestador -> TOTAIS -> indCPRB -> nfs*
            AppendText(idePrestServ, "cnpjPrestador", cnpjPrest, ns);
            AppendText(idePrestServ, "vlrTotalBruto", vlrBrutoNF, ns);
            AppendText(idePrestServ, "vlrTotalBaseRet", vlrBaseRet, ns);
            AppendText(idePrestServ, "vlrTotalRetPrinc", MoneyBR(retCalc), ns);
            AppendText(idePrestServ, "indCPRB", indCPRB, ns);

            var nfs = doc.CreateElement("nfs", ns);
            idePrestServ.AppendChild(nfs);

            var serie = string.IsNullOrWhiteSpace(r.SerieNF) ? "1" : r.SerieNF.Trim();
            AppendText(nfs, "serie", serie, ns);
            AppendText(nfs, "numDocto", nf, ns);
            AppendText(nfs, "dtEmissaoNF", dtEmissao, ns);
            AppendText(nfs, "vlrBruto", vlrBrutoNF, ns);
            if (!string.IsNullOrWhiteSpace(r.ObsNF))
                AppendText(nfs, "obs", r.ObsNF.Trim(), ns);

            var infoTpServ = doc.CreateElement("infoTpServ", ns);
            nfs.AppendChild(infoTpServ);
            AppendText(infoTpServ, "tpServico", tpServDigits, ns);
            AppendText(infoTpServ, "vlrBaseRet", vlrBaseRet, ns);
            AppendText(infoTpServ, "vlrRetencao", MoneyBR(retCalc), ns);

            return new Built2010(
                Reinf: doc.OuterXml,
                Id: id,
                TpInsc: 1,
                NrInsc: cnpjContrib,
                PerApur: perApur
            );
        }

        // =========================================================
        // BuildGrouped (N linhas = 1 evento com N NFs)
        // =========================================================
        /// <summary>
        /// Monta UM evento R-2010 com múltiplas NFs do mesmo agrupamento (período, estab, prestador, indObra).
        /// Ordem do XSD: cnpjPrestador -> totais -> indCPRB -> nfs(1..n).
        /// Retenção calculada pela alíquota derivada do indCPRB do grupo (1 => 3,5% ; 0 => 11%).
        /// </summary>
        public static Built2010 BuildGrouped(
            List<REINFSignerPedroV2.Excel.Row2010> linhas,
            byte tpAmb = 2,
            byte indRetif = 1,
            string? nrRecibo = null)
        {
            if (linhas == null || linhas.Count == 0)
                throw new ArgumentException("Nenhuma linha informada para o agrupamento R-2010.");

            if (indRetif == 2 && string.IsNullOrWhiteSpace(nrRecibo))
                throw new ArgumentException(
                    "nrRecibo é obrigatório para retificação (indRetif=2). " +
                    "Verifique se a coluna NrRecibo da planilha está preenchida.",
                    nameof(nrRecibo));

            if (indRetif != 1 && indRetif != 2)
                throw new ArgumentException(
                    $"indRetif deve ser 1 ou 2. Recebido: {indRetif}", nameof(indRetif));

            var r0 = linhas[0];

            // Cabeçalho
            var cnpjContrib = ParseUtil.OnlyDigits(r0.CnpjContrib);
            if (!(cnpjContrib.Length == 8 || cnpjContrib.Length == 14))
                throw new ArgumentException("CnpjContrib inválido (8 ou 14 dígitos).", nameof(r0.CnpjContrib));
            if (cnpjContrib.Length == 14 && !ParseUtil.IsValidCnpj(cnpjContrib))
                throw new ArgumentException("CnpjContrib inválido (DV).", nameof(r0.CnpjContrib));

            var perApur = ParseUtil.ToYearMonth(ParseUtil.CleanInvisibles(r0.PerApur));
            if (string.IsNullOrWhiteSpace(perApur) || perApur.Length != 7 || perApur[4] != '-')
                throw new ArgumentException("perApur inválido (YYYY-MM).", nameof(r0.PerApur));
            perApur = perApur.Trim().Replace('\u00A0', ' ').Replace("\u200B", string.Empty);

            var indObra = (r0.IndObra ?? "0").Trim();
            indObra = (indObra == "1") ? "1" : "0";

            var cnpjEstabTom = ParseUtil.OnlyDigits(r0.CnpjEstabTom);
            if (!(cnpjEstabTom.Length == 8 || cnpjEstabTom.Length == 14))
                throw new ArgumentException("CnpjEstabTom inválido (8 ou 14).", nameof(r0.CnpjEstabTom));
            if (cnpjEstabTom.Length == 14 && !ParseUtil.IsValidCnpj(cnpjEstabTom))
                throw new ArgumentException("CnpjEstabTom inválido (DV).", nameof(r0.CnpjEstabTom));

            var cnpjPrest = ParseUtil.OnlyDigits(r0.CnpjPrestador);
            if (cnpjPrest.Length != 14 || !ParseUtil.IsValidCnpj(cnpjPrest))
                throw new ArgumentException("CnpjPrestador inválido (14 dígitos com DV).", nameof(r0.CnpjPrestador));

            // Alíquota do grupo a partir do indCPRB (dominante "1")
            var indCprbGroup = linhas.Any(x => CleanIndCprb(x.IndCPRB) == "1") ? "1" : "0";
            var aliquota = (indCprbGroup == "1") ? 0.035m : 0.11m;

            string id = EventIdGenerator.Generate(1, cnpjContrib);
            const string ns = "http://www.reinf.esocial.gov.br/schemas/evtTomadorServicos/v2_01_02";

            var doc = new XmlDocument { PreserveWhitespace = true };

            var reinf = doc.CreateElement("Reinf", ns);
            doc.AppendChild(reinf);

            var evt = doc.CreateElement("evtServTom", ns);
            evt.SetAttribute("id", id);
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
            AppendText(ideContri, "tpInsc", "1", ns);
            AppendText(ideContri, "nrInsc", cnpjContrib, ns);

            // infoServTom / ideEstabObra
            var infoServTom = doc.CreateElement("infoServTom", ns);
            evt.AppendChild(infoServTom);

            var ideEstabObra = doc.CreateElement("ideEstabObra", ns);
            infoServTom.AppendChild(ideEstabObra);

            AppendText(ideEstabObra, "tpInscEstab", "1", ns);
            AppendText(ideEstabObra, "nrInscEstab", cnpjEstabTom, ns);
            AppendText(ideEstabObra, "indObra", indObra, ns);

            // idePrestServ
            var idePrestServ = doc.CreateElement("idePrestServ", ns);
            ideEstabObra.AppendChild(idePrestServ);

            // 1) cnpjPrestador
            AppendText(idePrestServ, "cnpjPrestador", cnpjPrest, ns);

            // === 1º PASSO: varrer e acumular dados/valores das NFs (NÃO escrever no XML ainda) ===
            var buffer = new List<(string serie, string nf, string dt, decimal bruto, string? obs, string tpServ, decimal baseRet, decimal ret)>();
            decimal totBruto = 0m, totBase = 0m, totRet = 0m;

            foreach (var r in linhas)
            {
                var nf = (r.NumNF ?? "").Trim();
                if (string.IsNullOrWhiteSpace(nf))
                    throw new ArgumentException("NumNF obrigatório.", nameof(r.NumNF));

                var dtEmissaoDt = ParseUtil.ParseDate(ParseUtil.CleanInvisibles(r.DtEmissaoNF));
                var dtEmissao = dtEmissaoDt.ToString("yyyy-MM-dd");
                if (dtEmissaoDt.ToString("yyyy-MM") != perApur)
                    throw new ArgumentException($"DtEmissaoNF ({dtEmissao}) deve estar no mesmo mês/ano de perApur ({perApur}).", nameof(r.DtEmissaoNF));

                var tpServDigits = ParseUtil.OnlyDigits(r.TpServ);
                if (string.IsNullOrWhiteSpace(tpServDigits) || tpServDigits.Length != 9 || tpServDigits == "000000000")
                    throw new ArgumentException($"TpServ inválido '{tpServDigits}' (Tabela 06, 9 dígitos).", nameof(r.TpServ));

                var bruto = MoneyToDecimal(MoneyBR(r.VlrBrutoNF));
                var baseRet = MoneyToDecimal(MoneyBR(r.VlrBaseRet));
                var ret = Round2(baseRet * aliquota);

                totBruto += bruto;
                totBase += baseRet;
                totRet += ret;

                var serie = string.IsNullOrWhiteSpace(r.SerieNF) ? "1" : r.SerieNF.Trim();
                buffer.Add((serie, nf, dtEmissao, bruto, r.ObsNF, tpServDigits, baseRet, ret));
            }

            // 2) Totais (ANTES de indCPRB e das NFs)
            AppendText(idePrestServ, "vlrTotalBruto", MoneyBR(totBruto), ns);
            AppendText(idePrestServ, "vlrTotalBaseRet", MoneyBR(totBase), ns);
            AppendText(idePrestServ, "vlrTotalRetPrinc", MoneyBR(totRet), ns);

            // 3) indCPRB (global do evento)
            AppendText(idePrestServ, "indCPRB", indCprbGroup, ns);

            // 4) Agora sim, escrever cada <nfs> (após totais e indCPRB)
            foreach (var it in buffer)
            {
                var nfs = doc.CreateElement("nfs", ns);
                idePrestServ.AppendChild(nfs);

                AppendText(nfs, "serie", it.serie, ns);
                AppendText(nfs, "numDocto", it.nf, ns);
                AppendText(nfs, "dtEmissaoNF", it.dt, ns);
                AppendText(nfs, "vlrBruto", MoneyBR(it.bruto), ns);
                if (!string.IsNullOrWhiteSpace(it.obs))
                    AppendText(nfs, "obs", it.obs!.Trim(), ns);

                var infoTpServ = doc.CreateElement("infoTpServ", ns);
                nfs.AppendChild(infoTpServ);
                AppendText(infoTpServ, "tpServico", it.tpServ, ns);
                AppendText(infoTpServ, "vlrBaseRet", MoneyBR(it.baseRet), ns);
                AppendText(infoTpServ, "vlrRetencao", MoneyBR(it.ret), ns);
            }

            return new Built2010(
                Reinf: doc.OuterXml,
                Id: id,
                TpInsc: 1,
                NrInsc: cnpjContrib,
                PerApur: perApur
            );
        }

        // =========================================================
        // BuildR9000 — evento de exclusão (R-9000) para R-2010
        // =========================================================
        /// <summary>
        /// Gera o XML do R-9000 para excluir um evento R-2010 já enviado.
        /// XML compacto sem indentação — crítico para a assinatura.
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
          $"<tpEvento>R-2010</tpEvento>" +
          $"<nrRecEvt>{System.Security.SecurityElement.Escape(nrRecEvt.Trim())}</nrRecEvt>" +
          $"<perApur>{perApur}</perApur>" +
          $"</infoExclusao>" +
          $"</evtExclusao>" +
          $"</Reinf>";

            return (xml, id);
        }
    }
}
