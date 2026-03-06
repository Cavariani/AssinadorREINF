using System;
using System.Net.Http;
using System.Net.Http.Headers;
using System.Security.Authentication;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading.Tasks;
using System.Xml;
using REINFSignerPedroV2.Core;

namespace REINFSignerPedroV2.Transport
{
    public static class ReinfRestClient
    {
        private static HttpClient CreateClient(X509Certificate2 cert)
        {
            var handler = new HttpClientHandler
            {
                ClientCertificateOptions = ClientCertificateOption.Manual,
                SslProtocols = SslProtocols.Tls12 | SslProtocols.Tls13,
                CheckCertificateRevocationList = true
            };
            handler.ClientCertificates.Add(cert);

            var http = new HttpClient(handler) { Timeout = TimeSpan.FromSeconds(90) };
            http.DefaultRequestHeaders.Accept.Clear();
            http.DefaultRequestHeaders.Accept.Add(new MediaTypeWithQualityHeaderValue("application/xml"));
            http.DefaultRequestHeaders.UserAgent.ParseAdd("REINFSignerPedroV2/1.0");
            return http;
        }

        private static string BaseUrl(bool producao) =>
            producao ? "https://reinf.receita.economia.gov.br"
                     : "https://pre-reinf.receita.economia.gov.br";

        public static async Task<string> EnviarAsync(string loteXml, X509Certificate2 cert, bool producao, IAppLogger log)
        {
            var baseUrl = BaseUrl(producao);
            var url = $"{baseUrl}/recepcao/lotes";

            using var http = CreateClient(cert);

            // Sem BOM e com charset utf-8 explícito
            using var content = new StringContent(loteXml, new UTF8Encoding(encoderShouldEmitUTF8Identifier: false), "application/xml");
            content.Headers.ContentType!.CharSet = "utf-8";

            log.Debug($"POST {url} (Content-Type: {content.Headers.ContentType}) …");
            var resp = await http.PostAsync(url, content).ConfigureAwait(false);
            var body = await resp.Content.ReadAsStringAsync().ConfigureAwait(false);

            log.Debug($"HTTP {(int)resp.StatusCode} {resp.ReasonPhrase}");
            log.Debug($"Resposta (primeiros 1000 chars): {(string.IsNullOrWhiteSpace(body) ? "<vazio>" : (body.Length > 1000 ? body[..1000] : body))}");

            if (!resp.IsSuccessStatusCode)
                throw new Exception("Nenhum endpoint de envio respondeu com sucesso. Veja o log.");

            // 1) tenta ler do corpo (protocoloEnvio, protocolo, protocoloLote, numeroProtocolo…)
            var protocolo = TryParseProtocolo(body);

            // 2) se não vier no corpo, tenta no header Location
            if (string.IsNullOrWhiteSpace(protocolo) && resp.Headers.Location != null)
            {
                var loc = resp.Headers.Location.ToString();
                var idx = loc.LastIndexOf('/');
                if (idx >= 0 && idx + 1 < loc.Length) protocolo = loc[(idx + 1)..];
            }

            if (string.IsNullOrWhiteSpace(protocolo))
            {
                log.Warn("Servidor não retornou número de protocolo no corpo nem no Location.");
                protocolo = "PROTOCOLO-NAO-IDENTIFICADO";
            }
            else
            {
                log.Success($"Protocolo do lote: {protocolo}");
            }

            return protocolo;
        }

        public static async Task<string> ConsultarAsync(
            string protocolo, X509Certificate2 cert, bool producao, IAppLogger? log = null)
        {
            var baseUrl = BaseUrl(producao);
            using var http = CreateClient(cert);

            // caminho principal
            var url1 = $"{baseUrl}/consulta/lotes/{Uri.EscapeDataString(protocolo)}";
            log?.Debug($"GET {url1} …");
            var resp1 = await http.GetAsync(url1).ConfigureAwait(false);
            var body1 = await resp1.Content.ReadAsStringAsync().ConfigureAwait(false);
            log?.Debug($"HTTP {(int)resp1.StatusCode} {resp1.ReasonPhrase}");
            if (resp1.IsSuccessStatusCode) return body1;

            // fallback com querystring
            var url2 = $"{baseUrl}/consulta/lotes?protocolo={Uri.EscapeDataString(protocolo)}";
            log?.Debug($"GET {url2} …");
            var resp2 = await http.GetAsync(url2).ConfigureAwait(false);
            var body2 = await resp2.Content.ReadAsStringAsync().ConfigureAwait(false);
            log?.Debug($"HTTP {(int)resp2.StatusCode} {resp2.ReasonPhrase}");
            if (resp2.IsSuccessStatusCode) return body2;

            throw new Exception("Falha na consulta do lote. Veja o log.");
        }

        private static string TryParseProtocolo(string xml)
        {
            try
            {
                var doc = new XmlDocument { PreserveWhitespace = true };
                doc.LoadXml(xml);
                // cobre os nomes que já vimos retornaremsv
                var n = doc.SelectSingleNode(
                    "//*[local-name()='protocoloEnvio' or local-name()='protocolo' or local-name()='protocoloLote' or local-name()='numeroProtocolo']");
                return n?.InnerText?.Trim() ?? "";
            }
            catch
            {
                return "";
            }
        }
    }
}
