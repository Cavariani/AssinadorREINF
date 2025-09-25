using System;
using System.Globalization;
using System.IO;
using System.Text;
using System.Xml;
using System.Xml.Serialization;
using REINFSignerPedroV2.Core;
using ES = REINFSignerPedroV2.Schemas;

namespace REINFSignerPedroV2.Xml
{
    public static class XmlBuilder4010
    {
        // Dinheiro no padrão pt-BR (sempre 2 casas, sem milhar)
        private static string MoneyBR(string? v)
        {
            if (string.IsNullOrWhiteSpace(v)) return "0,00";
            var s = v.Trim().Replace(".", ",");
            if (!decimal.TryParse(s, NumberStyles.Any, new CultureInfo("pt-BR"), out var d))
                d = 0m;
            return d.ToString("0.00", new CultureInfo("pt-BR"));
        }

        /// <summary>
        /// Monta o objeto Reinf (R-4010) a partir da linha do Excel.
        /// tpAmb: 1=Produção, 2=Homologação (default 2)
        /// </summary>
        public static Built4010 Build(REINFSignerPedroV2.Excel.Row4010 r, byte tpAmb = 2)
        {
            // --- Normalizações básicas ---
            var cnpjContrib = ParseUtil.OnlyDigits(r.CnpjContrib);

            // Se vier CPF do estabelecimento usa ele; senão usa o CNPJ do contribuinte
            var nrInscEstab = ParseUtil.OnlyDigits(
                string.IsNullOrWhiteSpace(r.CpfEstab) ? cnpjContrib : r.CpfEstab);

            // Define tipo da inscrição do estabelecimento: 1=CNPJ (14), 2=CPF (11)
            byte tpInscEstab = (byte)(nrInscEstab?.Length == 11 ? 2 : 1);

            var cpfBenef = ParseUtil.OnlyDigits(r.CpfBenef);
            var perApur = ParseUtil.ToYearMonth(r.PerApur);
            var dtFg = ParseUtil.ParseDate(r.DtFg);

            // ID do evento (atributo 'id' minúsculo conforme XSD)
            string id = EventIdGenerator.Generate(1, cnpjContrib); // 1 = CNPJ

            // --- ideEvento ---
            var ideEvento = new ES.ReinfEvtRetPFIdeEvento
            {
                indRetif = 1,
                nrRecibo = null,
                perApur = perApur,
                tpAmb = tpAmb,            // 1 prod, 2 homo
                procEmi = 1,              // aplicativo do contribuinte
                verProc = "ReinfSigner/2.0" // ≤ 20 chars
            };

            // --- ideContri ---
            var ideContri = new ES.ReinfEvtRetPFIdeContri
            {
                tpInsc = 1,                  // 1=CNPJ
                nrInsc = cnpjContrib
            };

            // --- infoPgto ---
            var infoPgto = new ES.ReinfEvtRetPFIdeEstabIdeBenefIdePgtoInfoPgto
            {
                dtFG = dtFg,


                // NÃO enviar indDecTerc por padrão (evita "Pattern failed" no gateway).
                // Caso precise, leia da planilha e defina aqui:
                // indDecTerc = (r.IndDecTerc ?? "").Trim(),

                vlrRendBruto = MoneyBR(r.VlrRend),
                vlrRendTrib = MoneyBR(r.VlrRend), // se houver coluna específica, ajuste aqui
                vlrIR = MoneyBR(r.VlrIrrf)
            };

            // RRA e Judicial: só envia se vier (evita elemento vazio)
            var rra = ParseUtil.MapSNOrNull(r.Rra);
            if (!string.IsNullOrWhiteSpace(rra))
                infoPgto.indRRA = rra;

            var indJud = ParseUtil.MapSNOrNull(r.IndJud);
            if (!string.IsNullOrWhiteSpace(indJud))
                infoPgto.indJud = indJud;

            // -------- FCI/SCP (NO SEU XSD É BYTE) --------
            // MapFciFlag retorna byte? (1, 2, null). A propriedade gerada é byte (com *Specified*).
            byte? fciFlag = ParseUtil.MapFciFlag(r.IndFciScp);
            if (fciFlag.HasValue && (fciFlag.Value == 1 || fciFlag.Value == 2))
            {
                infoPgto.indFciScp = fciFlag.Value;        // byte
                infoPgto.indFciScpSpecified = true;        // para serializar

                var cnpjFci = ParseUtil.OnlyDigits(r.CnpjFciScp);
                if (!string.IsNullOrWhiteSpace(cnpjFci))
                    infoPgto.nrInscFciScp = cnpjFci;

                if (!string.IsNullOrWhiteSpace(r.PercScp))
                    infoPgto.percSCP = ParseUtil.FmtPercBR4(r.PercScp); // ex.: 12,3456
            }
            // ---------------------------------------------

            // --- idePgto ---
            // natRend precisa ser código de 5 dígitos (Tabela 01)
            var _nat = ParseUtil.OnlyDigits(r.NatRend);
            if (_nat.Length != 5)
                throw new Exception("natRend inválido: esperado código de 5 dígitos da Tabela 01.");

            var idePgto = new ES.ReinfEvtRetPFIdeEstabIdeBenefIdePgto
            {
                natRend = _nat,
                infoPgto = new[] { infoPgto }
            };

            // --- ideBenef ---
            // Regra: OU cpfBenef OU nmBenef (nunca ambos)
            string? nmBenefToSend = null;
            string? cpfBenefToSend = null;

            if (!string.IsNullOrWhiteSpace(cpfBenef))
            {
                // Tem CPF -> manda só CPF; nmBenef NÃO vai
                cpfBenefToSend = cpfBenef;
            }
            else
            {
                // Sem CPF -> nome obrigatório
                nmBenefToSend = (r.NomeBenef ?? "").Trim();
                if (string.IsNullOrWhiteSpace(nmBenefToSend))
                    throw new Exception("nmBenef obrigatório quando cpfBenef não for informado.");
            }

            var ideBenef = new ES.ReinfEvtRetPFIdeEstabIdeBenef
            {
                idePgto = new[] { idePgto }
            };

            // Define só o que deve ir (XmlSerializer omite null)
            if (cpfBenefToSend != null) ideBenef.cpfBenef = cpfBenefToSend;
            if (nmBenefToSend != null) ideBenef.nmBenef = nmBenefToSend;

            // --- ideEstab ---
            var ideEstab = new ES.ReinfEvtRetPFIdeEstab
            {
                tpInscEstab = tpInscEstab,  // 1=CNPJ, 2=CPF
                nrInscEstab = nrInscEstab,
                ideBenef = ideBenef
            };

            // --- Evento completo ---
            var evt = new ES.ReinfEvtRetPF
            {
                ideEvento = ideEvento,
                ideContri = ideContri,
                ideEstab = ideEstab,
                id = id              // mantém 'id' (minúsculo)
            };

            var reinf = new ES.Reinf
            {
                evtRetPF = evt,
                Signature = null
            };

            return new Built4010(reinf, id, 1, cnpjContrib, perApur);
        }

        public static string Serialize(ES.Reinf reinf)
        {
            var ns = new XmlSerializerNamespaces();
            ns.Add(string.Empty, "http://www.reinf.esocial.gov.br/schemas/evt4010PagtoBeneficiarioPF/v2_01_02");

            var ser = new XmlSerializer(typeof(ES.Reinf));
            var settings = new XmlWriterSettings
            {
                Encoding = new UTF8Encoding(false),
                OmitXmlDeclaration = false,
                Indent = false,                 // deixa crú (ajuda a manter tudo estável)
                NewLineHandling = NewLineHandling.None
            };

            using var sw = new Utf8StringWriter();
            using (var xw = XmlWriter.Create(sw, settings))
                ser.Serialize(xw, reinf, ns);

            return sw.ToString();
        }

        private sealed class Utf8StringWriter : StringWriter
        {
            public override Encoding Encoding => new UTF8Encoding(false);
        }

        // usado pelo Form
        public readonly record struct Built4010(ES.Reinf Reinf, string Id, byte TpInsc, string NrInsc, string PerApur);
    }
}
    