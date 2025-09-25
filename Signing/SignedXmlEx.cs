using System.Xml;
using System.Security.Cryptography.Xml;

namespace REINFSignerPedroV2.Signing
{
    /// <summary>
    /// SignedXml com resolução de alvo por @Id/@id/@ID (REINF aceita variações).
    /// Mantém construtores para XmlDocument e elemento raiz.
    /// </summary>
    public sealed class SignedXmlEx : SignedXml
    {
        public SignedXmlEx() : base() { }
        public SignedXmlEx(XmlDocument? document) : base(document) { }
        public SignedXmlEx(XmlElement element) : base(element) { }

        public override XmlElement? GetIdElement(XmlDocument? document, string idValue)
        {
            if (document == null || string.IsNullOrEmpty(idValue))
                return base.GetIdElement(document, idValue);

            // 1) Tenta pela API nativa
            var byId = document.GetElementById(idValue);
            if (byId != null) return byId;

            // 2) Busca por atributos comuns Id/id/ID
            var elem = document.SelectSingleNode($"//*[@Id='{idValue}']") as XmlElement;
            if (elem != null) return elem;

            elem = document.SelectSingleNode($"//*[@id='{idValue}']") as XmlElement;
            if (elem != null) return elem;

            elem = document.SelectSingleNode($"//*[@ID='{idValue}']") as XmlElement;
            if (elem != null) return elem;

            return base.GetIdElement(document, idValue);
        }
    }
}
