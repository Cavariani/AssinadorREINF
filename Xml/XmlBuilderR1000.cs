using System;
using System.Xml;
using System.Text;
using REINFSignerPedroV2.Core; // ParseUtil
using REINFSignerPedroV2;      // EventIdGenerator
using REINFSignerPedroV2.Excel; // RowR1000

namespace REINFSignerPedroV2
{
    public static class XmlBuilderR1000
    {
        public sealed record Built(string Id, string NrInsc, byte TpInsc, string Xml);

        // ========= OVERLOAD NOVO =========
        // Usa diretamente a linha lida do Excel (se você quiser migrar o Form1 depois)
        public static Built Build(RowR1000 row, byte tpAmb)
        {
            return Build(
                cnpj: row.Cnpj,
                iniValid: row.IniValid,
                tpAmb: tpAmb,
                nmCtt: row.NmCtt,
                cpfCtt: row.CpfCtt,
                foneFixo: row.FoneFixo,
                email: row.Email,
                // opcionais:
                foneCel: row.FoneCel,
                classTrib: row.ClassTrib,
                indEscrituracao: row.IndEscrituracao,
                indDesoneracao: row.IndDesoneracao,
                indAcordoIsenMulta: row.IndAcordoIsenMulta,
                indSitPJ: row.IndSitPJ,
                cnpjSoftHouse: row.CnpjSoftHouse,
                razaoSoftHouse: row.RazaoSoftHouse,
                nomeContSoft: row.NomeContSoft,
                telefoneSoft: row.TelefoneSoft,
                emailSoft: row.EmailSoft
            );
        }

        /// <summary>
        /// Monta o R-1000 v2_01_02 (compat com Form1 atual).
        /// Se você quiser usar todos os campos, chame o overload Build(RowR1000 row, byte tpAmb).
        /// </summary>
        public static Built Build(
            string cnpj,
            string iniValid,   // "YYYY-MM"
            byte tpAmb,        // 1=Produção, 2=Homologação
            string nmCtt,
            string cpfCtt,
            string? foneFixo = null,
            string? email = null,
            // opcionais extras (se não vierem, defaults/regras serão aplicados)
            string? foneCel = null,
            string? classTrib = null,
            string? indEscrituracao = null,
            string? indDesoneracao = null,
            string? indAcordoIsenMulta = null,
            string? indSitPJ = null,
            string? cnpjSoftHouse = null,
            string? razaoSoftHouse = null,
            string? nomeContSoft = null,
            string? telefoneSoft = null,
            string? emailSoft = null
        )
        {
            // ===== Normalizações e checagens amigáveis =====
            var nrInsc = ParseUtil.OnlyDigits(cnpj);
            if (!(nrInsc.Length == 8 || nrInsc.Length == 14))
                throw new ArgumentException($"CNPJ inválido (esperado 8 ou 14 dígitos). Lido: '{cnpj}'", nameof(cnpj));
            if (nrInsc.Length == 14 && !ParseUtil.IsValidCnpj(nrInsc))
                throw new ArgumentException($"CNPJ inválido (dígitos verificadores). Lido: '{cnpj}'", nameof(cnpj));

            // iniValid YYYY-MM (higieniza invisíveis)
            iniValid = ParseUtil.ToYearMonth(ParseUtil.CleanInvisibles(iniValid));
            if (string.IsNullOrWhiteSpace(iniValid) || iniValid.Length != 7 || iniValid[4] != '-')
                throw new ArgumentException($"iniValid deve estar no formato YYYY-MM. Lido: '{iniValid}'", nameof(iniValid));

            // CPF contato (opcional): se vier, precisa de 11 dígitos com DV
            var cpf = ParseUtil.OnlyDigits(cpfCtt ?? "");
            if (!string.IsNullOrEmpty(cpf) && (!ParseUtil.IsValidCpf(cpf)))
                throw new ArgumentException($"CPF do contato inválido (11 dígitos com DV). Lido: '{cpfCtt}'", nameof(cpfCtt));

            // Normaliza/Defaults dos indicadores (se vierem vazios)
            static string Def(string? v, string dflt) => string.IsNullOrWhiteSpace(v) ? dflt : v.Trim();

            classTrib = Def(ParseUtil.OnlyDigits(classTrib), "99"); // default prático
            indEscrituracao = Def(ParseUtil.OnlyDigits(indEscrituracao), "1");
            indDesoneracao = Def(ParseUtil.OnlyDigits(indDesoneracao), "0");
            indAcordoIsenMulta = Def(ParseUtil.OnlyDigits(indAcordoIsenMulta), "0");
            indSitPJ = Def(ParseUtil.OnlyDigits(indSitPJ), "0");

            // Telefones/e-mails limpos
            foneFixo = ParseUtil.OnlyDigits(foneFixo);
            foneCel = ParseUtil.OnlyDigits(foneCel);
            telefoneSoft = ParseUtil.OnlyDigits(telefoneSoft);
            cnpjSoftHouse = ParseUtil.OnlyDigits(cnpjSoftHouse);
            email = ParseUtil.CleanInvisibles(email);
            emailSoft = ParseUtil.CleanInvisibles(emailSoft);

            // Se SoftHouse vier com 14 dígitos, validar DV (evita retorno MS1020)
            if (!string.IsNullOrWhiteSpace(cnpjSoftHouse) && cnpjSoftHouse.Length == 14 && !ParseUtil.IsValidCnpj(cnpjSoftHouse))
                throw new ArgumentException($"cnpjSoftHouse inválido (dígitos verificadores). Lido: '{cnpjSoftHouse}'", nameof(cnpjSoftHouse));

            const byte tpInsc = 1; // CNPJ
            var evtId = EventIdGenerator.Generate(tpInsc, nrInsc);

            const string ns = "http://www.reinf.esocial.gov.br/schemas/evtInfoContribuinte/v2_01_02";

            var doc = new XmlDocument { PreserveWhitespace = true };

            var reinf = doc.CreateElement("Reinf", ns);
            doc.AppendChild(reinf);

            // *** NOME CORRETO DO EVENTO ***
            var evt = doc.CreateElement("evtInfoContri", ns);
            evt.SetAttribute("id", evtId); // id minúsculo
            reinf.AppendChild(evt);

            // ideEvento
            var ideEvento = doc.CreateElement("ideEvento", ns);
            evt.AppendChild(ideEvento);

            AppendText(ideEvento, "tpAmb", tpAmb.ToString(), ns);
            AppendText(ideEvento, "procEmi", "1", ns);
            AppendText(ideEvento, "verProc", "REINFSignerPedroV2", ns);

            // ideContri
            var ideContri = doc.CreateElement("ideContri", ns);
            evt.AppendChild(ideContri);

            AppendText(ideContri, "tpInsc", tpInsc.ToString(), ns);
            AppendText(ideContri, "nrInsc", nrInsc, ns);

            // infoContri
            var infoContri = doc.CreateElement("infoContri", ns);
            evt.AppendChild(infoContri);

            var inclusao = doc.CreateElement("inclusao", ns);
            infoContri.AppendChild(inclusao);

            var idePeriodo = doc.CreateElement("idePeriodo", ns);
            inclusao.AppendChild(idePeriodo);

            AppendText(idePeriodo, "iniValid", iniValid, ns);

            var infoCadastro = doc.CreateElement("infoCadastro", ns);
            inclusao.AppendChild(infoCadastro);

            // indicadores + contato
            AppendText(infoCadastro, "classTrib", classTrib!, ns);
            AppendText(infoCadastro, "indEscrituracao", indEscrituracao!, ns);
            AppendText(infoCadastro, "indDesoneracao", indDesoneracao!, ns);
            AppendText(infoCadastro, "indAcordoIsenMulta", indAcordoIsenMulta!, ns);
            AppendText(infoCadastro, "indSitPJ", indSitPJ!, ns);

            var contato = doc.CreateElement("contato", ns);
            infoCadastro.AppendChild(contato);

            AppendText(contato, "nmCtt", nmCtt ?? "", ns);
            if (!string.IsNullOrEmpty(cpf)) AppendText(contato, "cpfCtt", cpf, ns);
            if (!string.IsNullOrWhiteSpace(foneFixo)) AppendText(contato, "foneFixo", foneFixo, ns);
            if (!string.IsNullOrWhiteSpace(foneCel)) AppendText(contato, "foneCel", foneCel, ns);
            if (!string.IsNullOrWhiteSpace(email)) AppendText(contato, "email", email.Trim(), ns);

            // SoftHouse (opcional)
            if (!string.IsNullOrWhiteSpace(cnpjSoftHouse))
            {
                var sh = doc.CreateElement("softHouse", ns);
                infoCadastro.AppendChild(sh);

                AppendText(sh, "cnpjSoftHouse", cnpjSoftHouse!, ns);
                if (!string.IsNullOrWhiteSpace(razaoSoftHouse)) AppendText(sh, "nmRazao", razaoSoftHouse!, ns);
                if (!string.IsNullOrWhiteSpace(nomeContSoft)) AppendText(sh, "nmCont", nomeContSoft!, ns);
                if (!string.IsNullOrWhiteSpace(telefoneSoft)) AppendText(sh, "telefone", telefoneSoft!, ns);
                if (!string.IsNullOrWhiteSpace(emailSoft)) AppendText(sh, "email", emailSoft!.Trim(), ns);
            }

            return new Built(evtId, nrInsc, tpInsc, doc.OuterXml);
        }

        private static void AppendText(XmlElement parent, string name, string value, string ns)
        {
            var el = parent.OwnerDocument!.CreateElement(name, ns);
            el.InnerText = value ?? "";
            parent.AppendChild(el);
        }
    }
}
