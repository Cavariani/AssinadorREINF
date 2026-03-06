using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Security.Cryptography.Xml;
using System.Text;
using System.Xml;

namespace REINFSignerPedroV2.Signing
{
    public static class ReinfXmlSigner
    {
        // ===== Certificado (.pfx) =====
        public static X509Certificate2 LoadPfx(string pfxPath, string? password)
        {
            var raw = File.ReadAllBytes(pfxPath);
            return new X509Certificate2(
                raw,
                password,
                X509KeyStorageFlags.UserKeySet |      // usa o store do usuário logado
                X509KeyStorageFlags.PersistKeySet |   // persiste a chave (necessário pro SChannel)
                X509KeyStorageFlags.Exportable        // opcional, mas útil para debug/backup
            );
        }


        // ===== Helpers internos =====
        private static void EnsureIdAttribute(XmlElement el)
        {
            // Normaliza para atributo "id" (minúsculo), removendo "Id" se existir.
            var id = el.GetAttribute("id");
            if (string.IsNullOrWhiteSpace(id))
            {
                id = el.GetAttribute("Id");
                if (!string.IsNullOrWhiteSpace(id))
                    el.RemoveAttribute("Id");
            }
            if (string.IsNullOrWhiteSpace(id))
                id = "ID" + Guid.NewGuid().ToString("N");

            el.SetAttribute("id", id);
        }

        private static XmlElement? FirstEvent(XmlDocument doc)
        {
            // Primeiro nó cujo local-name inicia por "evt" sob <Reinf>
            return doc.SelectSingleNode(
                "/*[local-name()='Reinf']/*[starts-with(local-name(),'evt')]"
            ) as XmlElement;
        }

        private static XmlElement? FindSignature(XmlDocument doc)
        {
            return doc.SelectSingleNode(
                "//*[local-name()='Signature' and namespace-uri()='http://www.w3.org/2000/09/xmldsig#']"
            ) as XmlElement;
        }

        private static void AddX509LeafOnly(KeyInfo ki, X509Certificate2 cert)
        {
            // Somente o certificado do titular, sem cadeia
            var leafOnly = new X509Certificate2(cert.RawData);

            var data = new KeyInfoX509Data();
            data.AddCertificate(leafOnly);     // <= APENAS 1 certificado

            ki.AddClause(data);                 // 1 <X509Data> com 1 <X509Certificate>
        }


        // ===== Assinatura R-4010 =====
        // Assinar no root <Reinf> (irmã do evento), referenciando o nó do evento por #id.
        // Transforms: [Exclusive C14N]
        public static string SignAtRoot(string unsignedXml, X509Certificate2 cert)
        {
            var doc = new XmlDocument { PreserveWhitespace = true };
            doc.LoadXml(unsignedXml);

            var evt = FirstEvent(doc) ?? throw new Exception("Elemento de evento não encontrado.");
            EnsureIdAttribute(evt);

            var root = doc.DocumentElement ?? throw new Exception("Root <Reinf> não encontrado.");

            var sx = new SignedXmlEx(doc)
            {
                SigningKey = cert.GetRSAPrivateKey()
            };

            sx.KeyInfo = new KeyInfo();
            AddX509LeafOnly(sx.KeyInfo, cert);

            sx.SignedInfo.CanonicalizationMethod = SignedXml.XmlDsigExcC14NTransformUrl;
            sx.SignedInfo.SignatureMethod = SignedXml.XmlDsigRSASHA256Url;

            var r = new Reference { Uri = "#" + evt.GetAttribute("id") };
            r.AddTransform(new XmlDsigExcC14NTransform()); // apenas exc-c14n
            sx.AddReference(r);

            sx.ComputeSignature();
            var sig = sx.GetXml();

            root.AppendChild(doc.ImportNode(sig, true));
            return doc.OuterXml;
        }

        // ===== Assinatura R-1000 =====
        // Assinar DENTRO do <evtInfoContribuinte> (enveloped), referenciando o próprio nó por #id.
        // Transforms: [enveloped-signature, Exclusive C14N]
        public static string SignR1000(string unsignedEventXml, X509Certificate2 cert, System.Xml.Schema.XmlSchemaSet? _ = null)
        {
            var doc = new XmlDocument { PreserveWhitespace = true };
            doc.LoadXml(unsignedEventXml);

            // aceita evtInfoContri (novo) e evtInfoContribuinte (legado)
            var evtInfo = doc.SelectSingleNode(
                "/*[local-name()='Reinf']//*[local-name()='evtInfoContri' or local-name()='evtInfoContribuinte']"
            ) as XmlElement ?? throw new Exception("Elemento <evtInfoContri/evtInfoContribuinte> não encontrado.");

            EnsureIdAttribute(evtInfo);

            var root = doc.DocumentElement ?? throw new Exception("Root <Reinf> não encontrado.");

            var sx = new SignedXmlEx(doc)
            {
                SigningKey = cert.GetRSAPrivateKey()
            };

            // KeyInfo: somente o certificado do titular (sem cadeia)
            sx.KeyInfo = new KeyInfo();
            AddX509LeafOnly(sx.KeyInfo, cert);

            // Algoritmos
            sx.SignedInfo.CanonicalizationMethod = SignedXml.XmlDsigExcC14NTransformUrl;
            sx.SignedInfo.SignatureMethod = SignedXml.XmlDsigRSASHA256Url;

            // Referência: o nó do evento; como a assinatura fica no root, NÃO usamos enveloped
            var r = new Reference { Uri = "#" + evtInfo.GetAttribute("id") };
            r.AddTransform(new XmlDsigExcC14NTransform());
            sx.AddReference(r);

            sx.ComputeSignature();
            var sig = sx.GetXml();

            // Assinatura como irmã do evento (no root <Reinf>)
            root.AppendChild(doc.ImportNode(sig, true));
            return doc.OuterXml;
        }


        // ===== Verificação local (com logs de algorítmos) =====
        public static bool VerifyLocal(string signedXml, out (string canon, string[] transforms) algos)
        {
            var ok = VerifyLocal(signedXml, out string canon, out string[] transforms);
            algos = (canon, transforms);
            return ok;
        }

        public static bool VerifyLocal(string signedXml, out string canonicalizationAlg, out string[] transforms)
        {
            canonicalizationAlg = "";
            transforms = Array.Empty<string>();

            var doc = new XmlDocument { PreserveWhitespace = true };
            doc.LoadXml(signedXml);

            var sigEl = FindSignature(doc);
            if (sigEl == null) return false;

            var sx = new SignedXmlEx(doc);
            sx.LoadXml(sigEl);

            canonicalizationAlg = sx.SignedInfo.CanonicalizationMethod;

            var list = new List<string>();
            if (sx.SignedInfo.References.Count > 0)
            {
                var r = (Reference)sx.SignedInfo.References[0];
                var chain = r.TransformChain;
                for (int i = 0; i < chain.Count; i++)
                {
                    if (chain[i] is Transform t && !string.IsNullOrEmpty(t.Algorithm))
                        list.Add(t.Algorithm);
                }
            }
            transforms = list.ToArray();

            return sx.CheckSignature();
        }


        //METODO PARA O EVENTO R9000 (RETIFICAÇÃO - EXCLUSÃO)
        public static string SignR9000(string unsignedXml, X509Certificate2 cert)
        {
            var doc = new XmlDocument { PreserveWhitespace = true };
            doc.LoadXml(unsignedXml);

            var evt = doc.SelectSingleNode(
                "/*[local-name()='Reinf']/*[local-name()='evtExclusao']"
            ) as XmlElement ?? throw new Exception("Elemento <evtExclusao> não encontrado.");

            var id = evt.GetAttribute("id");
            if (string.IsNullOrWhiteSpace(id))
                id = evt.GetAttribute("Id");
            if (string.IsNullOrWhiteSpace(id))
                throw new Exception("evtExclusao sem atributo id.");

            var root = doc.DocumentElement!;
            var sx = new SignedXmlEx(doc) { SigningKey = cert.GetRSAPrivateKey() };
            sx.KeyInfo = new KeyInfo();
            AddX509LeafOnly(sx.KeyInfo, cert);

            // Mesmos algoritmos do R-1000 (C14N inclusivo)
            sx.SignedInfo.CanonicalizationMethod = SignedXml.XmlDsigCanonicalizationUrl;
            sx.SignedInfo.SignatureMethod = SignedXml.XmlDsigRSASHA256Url;

            var r = new Reference { Uri = "#" + id };
            r.AddTransform(new XmlDsigEnvelopedSignatureTransform());
            r.AddTransform(new XmlDsigC14NTransform());
            sx.AddReference(r);

            sx.ComputeSignature();
            root.AppendChild(doc.ImportNode(sx.GetXml(), true));
            return doc.OuterXml;
        }








        // ===== Recomputar digest (debug MS0017) =====
        public static bool TryRecomputeDigestForDebug(string signedXml, out string expected, out string calculated)
        {
            expected = "";
            calculated = "";

            try
            {
                var doc = new XmlDocument { PreserveWhitespace = true };
                doc.LoadXml(signedXml);

                // acha a <Signature>
                var sigEl = doc.SelectSingleNode(
                    "//*[local-name()='Signature' and namespace-uri()='http://www.w3.org/2000/09/xmldsig#']"
                ) as XmlElement;
                if (sigEl == null) return false;

                var sx = new SignedXmlEx(doc);
                sx.LoadXml(sigEl);
                if (sx.SignedInfo.References.Count == 0) return false;

                var r = (Reference)sx.SignedInfo.References[0];
                expected = Convert.ToBase64String(r.DigestValue ?? Array.Empty<byte>());

                // resolve o alvo do Reference (#id)
                var uri = r.Uri;
                var id = (uri != null && uri.StartsWith("#")) ? uri.Substring(1) : "";
                var target = sx.GetIdElement(doc, id);
                if (target == null) return false;

                // pipeline de transforms: aceita Stream / XmlDocument / XmlNodeList
                object current = new MemoryStream(Encoding.UTF8.GetBytes(target.OuterXml));
                var chain = r.TransformChain;

                for (int i = 0; i < chain.Count; i++)
                {
                    if (chain[i] is Transform t)
                    {
                        t.LoadInput(current);

                        // não force Stream aqui: deixe a transform decidir o tipo de saída
                        current = t.GetOutput();
                        if (current is Stream s1) { s1.Position = 0; }
                    }
                }

                // precisamos de bytes pra calcular o SHA-256
                Stream finalStream = current as Stream;
                if (finalStream == null)
                {
                    if (current is XmlDocument xd)
                    {
                        finalStream = new MemoryStream(Encoding.UTF8.GetBytes(xd.OuterXml));
                    }
                    else if (current is XmlNodeList nl)
                    {
                        // serializa nós concatenando OuterXml (suficiente para debug)
                        var sb = new StringBuilder();
                        foreach (XmlNode n in nl) if (n is XmlElement xe) sb.Append(xe.OuterXml);
                        finalStream = new MemoryStream(Encoding.UTF8.GetBytes(sb.ToString()));
                    }
                    else
                    {
                        // tipo inesperado — apenas desiste silenciosamente
                        return false;
                    }
                }

                using var sha256 = System.Security.Cryptography.SHA256.Create();
                finalStream.Position = 0;
                calculated = Convert.ToBase64String(sha256.ComputeHash(finalStream));
                return expected == calculated;
            }
            catch
            {
                // nunca propague exceção para não derrubar o processamento da linha
                expected = "";
                calculated = "";
                return false;
            }
        }

    }
}
