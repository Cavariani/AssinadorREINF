using System;
using System.Collections.Generic;
using System.Xml;

namespace REINFSignerPedroV2.Core
{
    /// <summary>
    /// Parseia o XML de retorno da consulta de lote e extrai os nrRecibo por id de evento.
    ///
    /// O XML de retorno bem-sucedido da API REINF tem a estrutura:
    ///   <retornoLoteEventos>
    ///     <retornoEventos>
    ///       <retornoEvento id="evt-XXXX">
    ///         <retEvt>
    ///           <ideEvento nrRec="1234-56-..." />   ← aqui fica o recibo individual
    ///         </retEvt>
    ///       </retornoEvento>
    ///     </retornoEventos>
    ///   </retornoLoteEventos>
    ///
    /// Este parser também lida com variações observadas na prática (atributo ou elemento).
    /// </summary>
    public static class ReceiptParser
    {
        /// <summary>
        /// Retorna um dicionário: id-do-evento → nrRecibo.
        /// O id-do-evento é o mesmo gerado pelo EventIdGenerator (atributo id/Id do nó evt*).
        /// </summary>
        public static Dictionary<string, string> ExtractRecibos(string retornoXml)
        {
            var result = new Dictionary<string, string>(StringComparer.Ordinal);
            if (string.IsNullOrWhiteSpace(retornoXml)) return result;

            try
            {
                var doc = new XmlDocument { PreserveWhitespace = false };
                doc.LoadXml(retornoXml);

                // Cada bloco de retorno de evento
                var nodes = doc.SelectNodes("//*[local-name()='evento']");
                if (nodes == null) return result;

                foreach (XmlElement node in nodes)
                {
                    // O atributo "id" do retornoEvento referencia o id do evento enviado
                    var evtId = node.GetAttribute("Id");
                    if (string.IsNullOrWhiteSpace(evtId))
                        evtId = node.GetAttribute("id");
                    if (string.IsNullOrWhiteSpace(evtId)) continue;

                    // Tenta ler o nrRecibo de múltiplas formas (a Receita já retornou das duas)
                    var nrRecibo = TryGetNrRecibo(node);
                    if (!string.IsNullOrWhiteSpace(nrRecibo))
                        result[evtId] = nrRecibo!;
                }
            }
            catch { /* retorna o que tiver */ }

            return result;
        }

        private static string? TryGetNrRecibo(XmlElement retornoEvento)
        {
            // Forma 1: atributo nrRec no ideEvento
            var ideEvento = retornoEvento.SelectSingleNode(".//*[local-name()='ideEvento']") as XmlElement;
            if (ideEvento != null)
            {
                var v = ideEvento.GetAttribute("nrRec");
                if (!string.IsNullOrWhiteSpace(v)) return v;

                // variação: atributo nrRecibo
                v = ideEvento.GetAttribute("nrRecibo");
                if (!string.IsNullOrWhiteSpace(v)) return v;
            }

            // Forma 2: elemento <nrRec> ou <nrRecibo> em qualquer posição dentro do retorno
            // Forma 2: elemento <nrRec> ou <nrRecibo> em qualquer posição dentro do retorno
            var nrRecNode = retornoEvento.SelectSingleNode(
                ".//*[local-name()='nrRec' or local-name()='nrRecibo' or local-name()='numeroRecibo' or local-name()='nrRecArqBase']");
            if (nrRecNode != null && !string.IsNullOrWhiteSpace(nrRecNode.InnerText))
                return nrRecNode.InnerText.Trim();

            return null;
        }

        /// <summary>
        /// Extrai o código de resposta geral do lote (ex: "0" = sucesso, "1" = aguardando).
        /// </summary>
        public static string? GetCdResposta(string retornoXml)
        {
            try
            {
                var doc = new XmlDocument();
                doc.LoadXml(retornoXml);
                return doc.SelectSingleNode("//*[local-name()='cdResposta']")?.InnerText?.Trim();
            }
            catch { return null; }
        }
    }
}