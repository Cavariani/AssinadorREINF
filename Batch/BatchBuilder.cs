using System.Collections.Generic;
using System.Text;

namespace REINFSignerPedroV2.Batch
{
    public class BatchBuilder
    {
        private readonly List<(string id, string xml, byte tpInsc, string nrInsc)> _events = new();

        public void AddEvent(string id, string xml, byte tpInsc, string nrInsc)
            => _events.Add((id, xml, tpInsc, nrInsc));

        public (byte tpInsc, string nrInsc) FirstContrib()
            => _events.Count > 0 ? (_events[0].tpInsc, _events[0].nrInsc) : throw new System.InvalidOperationException("Sem eventos no lote (nenhuma assinatura concluída).");

        /// <summary>
        /// Gera um lote bem-formado com uma única declaração XML no topo.
        /// </summary>
        public string BuildXml(byte tpInsc, string nrInsc)
        {
            var sb = new StringBuilder();

            sb.AppendLine(@"<?xml version=""1.0"" encoding=""utf-8""?>");
            sb.AppendLine(@"<Reinf xmlns=""http://www.reinf.esocial.gov.br/schemas/envioLoteEventosAssincrono/v1_00_00"">");
            sb.AppendLine(@"  <envioLoteEventos>");
            sb.AppendLine(@"    <ideContribuinte>");
            sb.AppendLine($"      <tpInsc>{tpInsc}</tpInsc>");
            sb.AppendLine($"      <nrInsc>{nrInsc}</nrInsc>");
            sb.AppendLine(@"    </ideContribuinte>");
            sb.AppendLine(@"    <eventos>");

            foreach (var e in _events)
            {
                sb.AppendLine($@"      <evento Id=""{e.id}"">");
                sb.AppendLine(StripXmlDecl(e.xml));
                sb.AppendLine(@"      </evento>");
            }

            sb.AppendLine(@"    </eventos>");
            sb.AppendLine(@"  </envioLoteEventos>");
            sb.AppendLine(@"</Reinf>");

            return sb.ToString();
        }

        private static string StripXmlDecl(string xml)
        {
            if (string.IsNullOrEmpty(xml)) return string.Empty;

            // remove BOM, se houver
            if (xml.Length > 0 && xml[0] == '\uFEFF')
                xml = xml.Substring(1);

            // NÃO dá TrimStart no conteúdo do evento
            // Apenas remove a declaração XML se existir logo no início
            if (xml.StartsWith("<?xml", StringComparison.OrdinalIgnoreCase))
            {
                int end = xml.IndexOf("?>");
                if (end >= 0) xml = xml.Substring(end + 2);
            }

            // Devolve crú, sem trims
            return xml;
        }

    }
}
