using REINFSignerPedroV2.Batch;
using REINFSignerPedroV2.Core;
using REINFSignerPedroV2.Excel;
using REINFSignerPedroV2.Signing;
using REINFSignerPedroV2.Transport;
using REINFSignerPedroV2.Xml; // XmlBuilder4010 / XmlBuilder4020 / XmlBuilderR1000
using System;
using System.Collections.Generic; // Dictionary<>
using System.Drawing;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using System.Xml;

namespace REINFSignerPedroV2
{
    public partial class Form1 : Form, IAppLogger
    {
        private X509Certificate2? _cert;
        private bool _producao;
        private string? _lastProtocolo;
        private string? _lastRunOutDir;

        // Dropdown de eventos (sem designer)
        private ComboBox cmbAba;

        public Form1()
        {
            InitializeComponent();

            // defaults
            txtOut.Text = Path.Combine(AppContext.BaseDirectory, "out");
            cmbAmb.Items.AddRange(new object[] { "Homologação", "Produção" });
            cmbAmb.SelectedIndex = 0;
            rtbLog.Font = new Font("Consolas", 10f);

            // dropdown de eventos
            cmbAba = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            cmbAba.Items.AddRange(new object[] {
                "R4010 - Beneficiário Pessoa Física",
                "R4020 - Pagamentos Pessoa Jurídica",
                "R1000 - Cadastro de Contribuinte",
                // "R2010 - Retenção de Serviços Tomados (em breve)"
            });
            cmbAba.SelectedIndex = 0;

            // posiciona no lugar do txtAba
            cmbAba.SetBounds(txtAba.Left, txtAba.Top, txtAba.Width, txtAba.Height);
            this.Controls.Add(cmbAba);
            txtAba.Visible = false; // fallback legacy
        }

        // ===== helper: extrai o código curto a partir do rótulo do combo =====
        private static string ToEventKey(string? labelOrCode)
        {
            var s = (labelOrCode ?? "").Trim();
            if (s.Length == 0) return "R4010";
            int i = s.IndexOfAny(new[] { ' ', '-', '—' });
            var key = (i > 0 ? s.Substring(0, i) : s).Trim().ToUpperInvariant();

            switch (key)
            {
                case "R1000":
                case "R4010":
                case "R4020":
                case "R2010": // deixado aqui para futura ativação
                    return key;
                default:
                    return "R4010";
            }
        }

        // ===== logger visual simples =====
        public void Info(string msg) => Write(msg, Color.Black, "ℹ️");
        public void Debug(string msg) => Write(msg, Color.DimGray, "🔎");
        public void Warn(string msg) => Write(msg, Color.RoyalBlue, "📣");
        public void Error(string msg) => Write(msg, Color.Firebrick, "❌");
        public void Success(string msg) => Write(msg, Color.ForestGreen, "✅");

        private void Write(string msg, Color color, string icon)
        {
            if (InvokeRequired) { BeginInvoke(new Action<string, Color, string>(Write), msg, color, icon); return; }
            var ts = DateTime.Now.ToString("HH:mm:ss.fff");
            rtbLog.SelectionColor = color;
            rtbLog.AppendText($"[{ts}] {icon} {msg}{Environment.NewLine}");
            rtbLog.SelectionColor = rtbLog.ForeColor;
            rtbLog.ScrollToCaret();
        }

        // ===== UI =====
        private void btnExcel_Click(object sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog { Title = "Selecione a planilha", Filter = "Excel (*.xlsx;*.xlsm)|*.xlsx;*.xlsm|Todos (*.*)|*.*" };
            if (ofd.ShowDialog(this) == DialogResult.OK) txtExcel.Text = ofd.FileName;
        }

        private void btnOut_Click(object sender, EventArgs e)
        {
            using var fbd = new FolderBrowserDialog { Description = "Selecione a pasta de saída" };
            if (fbd.ShowDialog(this) == DialogResult.OK) txtOut.Text = fbd.SelectedPath;
        }

        private void btnPfx_Click(object sender, EventArgs e)
        {
            using var ofd = new OpenFileDialog { Title = "Selecione o certificado A1 (.pfx/.p12)", Filter = "Certificado A1 (*.pfx;*.p12)|*.pfx;*.p12|Todos (*.*)|*.*" };
            if (ofd.ShowDialog(this) == DialogResult.OK) txtPfx.Text = ofd.FileName;
        }

        private async void btnGerar_Click(object sender, EventArgs e)
        {
            string? runDir = null;

            try
            {
                btnGerar.Enabled = btnExcel.Enabled = btnOut.Enabled = btnPfx.Enabled = false;
                rtbLog.Clear();

                if (!File.Exists(txtExcel.Text))
                {
                    Warn("Selecione uma planilha válida.");
                    return;
                }
                if (string.IsNullOrWhiteSpace(txtAba.Text))
                    txtAba.Text = "R4010"; // fallback

                if (!Directory.Exists(txtOut.Text))
                    Directory.CreateDirectory(txtOut.Text);

                bool producao = (cmbAmb.SelectedIndex == 1);
                var eventType = ToEventKey((cmbAba.SelectedItem as string) ?? txtAba.Text);

                Info($"Ambiente: {(producao ? "Produção" : "Homologação")}");
                Info($"Lendo planilha: {txtExcel.Text} (evento: {eventType})");

                runDir = Path.Combine(txtOut.Text, DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                Directory.CreateDirectory(runDir);

                var loteBuilder = new BatchBuilder();
                int ok = 0, fail = 0;

                switch (eventType)
                {
                    case "R4010":
                        {
                            Warn("Antes do R-4010, garanta que há um R-1000 vigente para o CNPJ (iniValid ≤ perApur).");

                            var rows = ExcelReader4010.Load(txtExcel.Text, "R4010", this).ToList();
                            Success($"Planilha lida. Linhas válidas: {rows.Count}");

                            // Mapa R1000 (vigência)
                            var r1000Map = new Dictionary<string, string>(StringComparer.Ordinal);
                            try
                            {
                                var r1000Rows = ExcelReaderR1000.Load(txtExcel.Text, "R1000", this).ToList();
                                foreach (var rr in r1000Rows)
                                {
                                    var cnpj = ParseUtil.OnlyDigits(rr.CNPJ);
                                    if (string.IsNullOrWhiteSpace(cnpj) || !(cnpj.Length == 8 || cnpj.Length == 14)) continue;
                                    var ini = ParseUtil.ToYearMonth(rr.IniValid);
                                    if (string.IsNullOrWhiteSpace(ini) || ini.Length != 7) continue;
                                    if (!r1000Map.TryGetValue(cnpj, out var cur) || string.CompareOrdinal(ini, cur) < 0)
                                        r1000Map[cnpj] = ini;
                                }
                                Info($"R-1000 mapeados: {r1000Map.Count} CNPJ(s).");
                            }
                            catch (Exception ex)
                            {
                                Warn("Não foi possível ler a aba R1000 para validar vigência. Prosseguindo. Detalhe: " + ex.Message);
                            }

                            int idx = 0;
                            foreach (var r in rows)
                            {
                                idx++;
                                try
                                {
                                    var cnpjContrib = ParseUtil.OnlyDigits(r.CnpjContrib);
                                    var perApurYM = ParseUtil.ToYearMonth(r.PerApur);

                                    if (string.IsNullOrWhiteSpace(cnpjContrib) || !(cnpjContrib.Length == 8 || cnpjContrib.Length == 14))
                                        throw new Exception("CnpjContrib inválido (esperado 8 ou 14 dígitos).");

                                    if (string.IsNullOrWhiteSpace(perApurYM) || perApurYM.Length != 7)
                                        throw new Exception("perApur inválido (esperado YYYY-MM).");

                                    if (r1000Map.Count > 0)
                                    {
                                        if (!r1000Map.TryGetValue(cnpjContrib, out var iniValid) || string.IsNullOrWhiteSpace(iniValid))
                                            throw new Exception($"não há R-1000 vigente para {cnpjContrib} (faltando inclusão).");
                                        if (string.CompareOrdinal(iniValid, perApurYM) > 0)
                                            throw new Exception($"R-1000 iniValid={iniValid} > perApur={perApurYM}.");
                                    }

                                    byte tpAmb = (byte)(producao ? 1 : 2);
                                    var built = XmlBuilder4010.Build(r, tpAmb);
                                    string unsignedXml = XmlBuilder4010.Serialize(built.Reinf);

                                    var cpfBenefDigits = ParseUtil.OnlyDigits(r.CpfBenef);
                                    var baseName = $"R4010_{built.NrInsc}_{built.PerApur}_{cpfBenefDigits}_{idx}.xml";
                                    var path = Path.Combine(runDir, baseName);
                                    File.WriteAllText(path, unsignedXml, new UTF8Encoding(false));
                                    Success($"[OK] {baseName}");

                                    string finalXml = unsignedXml;
                                    if (chkAssinarEnviar.Checked)
                                    {
                                        if (!File.Exists(txtPfx.Text)) { Error("Informe o .pfx para assinar."); return; }
                                        if (string.IsNullOrEmpty(txtPwd.Text)) { Error("Informe a senha do .pfx."); return; }
                                        _cert ??= ReinfXmlSigner.LoadPfx(txtPfx.Text, txtPwd.Text);
                                        Info($"Certificado: {_cert.Subject} | Thumb: {_cert.Thumbprint}");

                                        finalXml = ReinfXmlSigner.SignAtRoot(unsignedXml, _cert);

                                        var okLocal = ReinfXmlSigner.VerifyLocal(finalXml, out var algos);
                                        Info($"Verificação local = {okLocal}; C14N={algos.canon}; Transforms=[{string.Join(", ", algos.transforms ?? Array.Empty<string>())}]");

                                        if (ReinfXmlSigner.TryRecomputeDigestForDebug(finalXml, out var esperado, out var calc))
                                            Info($"Digest confere? {string.Equals(esperado, calc, StringComparison.Ordinal)} | esperado={esperado} | calc={calc}");

                                        var hasSigInsideEvt = ContainsSignatureInsideEvent(finalXml);
                                        Info($"Signature dentro do evento? {hasSigInsideEvt}");

                                        var signedPath = Path.Combine(runDir, Path.GetFileNameWithoutExtension(path) + ".assinado.xml");
                                        File.WriteAllText(signedPath, finalXml, new UTF8Encoding(false));
                                        Success($"ASSINADO: {Path.GetFileName(signedPath)}");

                                        loteBuilder.AddEvent(built.Id, finalXml, built.TpInsc, built.NrInsc);
                                        ok++;
                                    }
                                    else ok++;
                                }
                                catch (Exception ex)
                                {
                                    fail++;
                                    Error($"Linha {idx} falhou: {ex.Message}");
                                    Error(ex.ToString());
                                }
                            }

                            break;
                        }

                    case "R4020":
                        {
                            Warn("Antes do R-4020, garanta que há um R-1000 vigente para o CNPJ (iniValid ≤ perApur).");

                            var rows = ExcelReader4020.Load(txtExcel.Text, "R4020", this).ToList();
                            Success($"Planilha lida. Linhas válidas: {rows.Count}");

                            // Mapa R1000 (vigência)
                            var r1000Map = new Dictionary<string, string>(StringComparer.Ordinal);
                            try
                            {
                                var r1000Rows = ExcelReaderR1000.Load(txtExcel.Text, "R1000", this).ToList();
                                foreach (var rr in r1000Rows)
                                {
                                    var cnpj = ParseUtil.OnlyDigits(rr.CNPJ);
                                    if (string.IsNullOrWhiteSpace(cnpj) || !(cnpj.Length == 8 || cnpj.Length == 14)) continue;
                                    var ini = ParseUtil.ToYearMonth(rr.IniValid);
                                    if (string.IsNullOrWhiteSpace(ini) || ini.Length != 7) continue;
                                    if (!r1000Map.TryGetValue(cnpj, out var cur) || string.CompareOrdinal(ini, cur) < 0)
                                        r1000Map[cnpj] = ini;
                                }
                                Info($"R-1000 mapeados: {r1000Map.Count} CNPJ(s).");
                            }
                            catch (Exception ex)
                            {
                                Warn("Não foi possível ler a aba R1000 para validar vigência. Prosseguindo. Detalhe: " + ex.Message);
                            }

                            int idx = 0;
                            foreach (var r in rows)
                            {
                                idx++;
                                try
                                {
                                    var cnpjContrib = ParseUtil.OnlyDigits(r.CnpjContrib);
                                    var perApurYM = ParseUtil.ToYearMonth(r.PerApur);

                                    if (string.IsNullOrWhiteSpace(cnpjContrib) || !(cnpjContrib.Length == 8 || cnpjContrib.Length == 14))
                                        throw new Exception("CnpjContrib inválido (esperado 8 ou 14 dígitos).");

                                    if (string.IsNullOrWhiteSpace(perApurYM) || perApurYM.Length != 7)
                                        throw new Exception("perApur inválido (esperado YYYY-MM).");

                                    if (r1000Map.Count > 0)
                                    {
                                        if (!r1000Map.TryGetValue(cnpjContrib, out var iniValid) || string.IsNullOrWhiteSpace(iniValid))
                                            throw new Exception($"não há R-1000 vigente para {cnpjContrib} (faltando inclusão).");
                                        if (string.CompareOrdinal(iniValid, perApurYM) > 0)
                                            throw new Exception($"R-1000 iniValid={iniValid} > perApur={perApurYM}.");
                                    }

                                    byte tpAmb = (byte)(producao ? 1 : 2);
                                    var built = XmlBuilder4020.Build(r, tpAmb);
                                    string unsignedXml = XmlBuilder4020.Serialize(built.Reinf);

                                    var baseName = $"R4020_{built.NrInsc}_{built.PerApur}_{idx}.xml";
                                    var path = Path.Combine(runDir, baseName);
                                    File.WriteAllText(path, unsignedXml, new UTF8Encoding(false));
                                    Success($"[OK] {baseName}");

                                    string finalXml = unsignedXml;
                                    if (chkAssinarEnviar.Checked)
                                    {
                                        if (!File.Exists(txtPfx.Text)) { Error("Informe o .pfx para assinar."); return; }
                                        if (string.IsNullOrEmpty(txtPwd.Text)) { Error("Informe a senha do .pfx."); return; }
                                        _cert ??= ReinfXmlSigner.LoadPfx(txtPfx.Text, txtPwd.Text);
                                        Info($"Certificado: {_cert.Subject} | Thumb: {_cert.Thumbprint}");

                                        finalXml = ReinfXmlSigner.SignAtRoot(unsignedXml, _cert);

                                        var okLocal = ReinfXmlSigner.VerifyLocal(finalXml, out var algos);
                                        Info($"Verificação local = {okLocal}; C14N={algos.canon}; Transforms=[{string.Join(", ", algos.transforms ?? Array.Empty<string>())}]");

                                        if (ReinfXmlSigner.TryRecomputeDigestForDebug(finalXml, out var esperado, out var calc))
                                            Info($"Digest confere? {string.Equals(esperado, calc, StringComparison.Ordinal)} | esperado={esperado} | calc={calc}");

                                        var signedPath = Path.Combine(runDir, Path.GetFileNameWithoutExtension(path) + ".assinado.xml");
                                        File.WriteAllText(signedPath, finalXml, new UTF8Encoding(false));
                                        Success($"ASSINADO: {Path.GetFileName(signedPath)}");

                                        loteBuilder.AddEvent(built.Id, finalXml, built.TpInsc, built.NrInsc);
                                        ok++;
                                    }
                                    else ok++;
                                }
                                catch (Exception ex)
                                {
                                    fail++;
                                    Error($"Linha {idx} falhou: {ex.Message}");
                                    Error(ex.ToString());
                                }
                            }

                            break;
                        }

                    case "R1000":
                        {
                            var rows = ExcelReaderR1000.Load(txtExcel.Text, "R1000", this).ToList();
                            Success($"Planilha lida. Linhas válidas: {rows.Count}");

                            int idx = 0;
                            foreach (var r in rows)
                            {
                                idx++;
                                try
                                {
                                    byte tpAmb = (byte)(producao ? 1 : 2);

                                    var built = XmlBuilderR1000.Build(
                                        cnpj: r.CNPJ,
                                        iniValid: r.IniValid,
                                        tpAmb: tpAmb,
                                        nmCtt: r.NomeContato,
                                        cpfCtt: r.CpfContato,
                                        foneFixo: r.FoneContato,
                                        email: r.EmailContato
                                    );

                                    string unsignedXml = built.Xml;

                                    var baseName = $"R1000_{built.NrInsc}_{idx}.xml";
                                    var path = Path.Combine(runDir, baseName);
                                    File.WriteAllText(path, unsignedXml, new UTF8Encoding(false));
                                    Success($"[OK] {baseName}");

                                    string finalXml = unsignedXml;

                                    if (chkAssinarEnviar.Checked)
                                    {
                                        if (!File.Exists(txtPfx.Text)) { Error("Informe o .pfx para assinar."); return; }
                                        if (string.IsNullOrEmpty(txtPwd.Text)) { Error("Informe a senha do .pfx."); return; }
                                        _cert ??= ReinfXmlSigner.LoadPfx(txtPfx.Text, txtPwd.Text);
                                        Info($"Certificado: {_cert.Subject} | Thumb: {_cert.Thumbprint}");

                                        finalXml = ReinfXmlSigner.SignR1000(unsignedXml, _cert);

                                        var okLocal = ReinfXmlSigner.VerifyLocal(finalXml, out var algos);
                                        Info($"Verificação local R1000 = {okLocal}; C14N={algos.canon}; Transforms=[{string.Join(", ", algos.transforms ?? Array.Empty<string>())}]");

                                        if (ReinfXmlSigner.TryRecomputeDigestForDebug(finalXml, out var esperado, out var calc))
                                            Info($"Digest R1000 confere? {string.Equals(esperado, calc, StringComparison.Ordinal)} | esperado={esperado} | calc={calc}");

                                        var hasSigInsideEvt = ContainsSignatureInsideEvent(finalXml);
                                        Info($"Signature dentro do evento (R1000)? {hasSigInsideEvt}");

                                        var signedPath = Path.Combine(runDir, Path.GetFileNameWithoutExtension(path) + ".assinado.xml");
                                        File.WriteAllText(signedPath, finalXml, new UTF8Encoding(false));
                                        Success($"ASSINADO: {Path.GetFileName(signedPath)}");

                                        loteBuilder.AddEvent(built.Id, finalXml, built.TpInsc, built.NrInsc);
                                        ok++;
                                    }
                                    else ok++;
                                }
                                catch (Exception ex)
                                {
                                    fail++;
                                    Error($"Linha {idx} falhou: {ex.Message}");
                                    Error(ex.ToString());
                                }
                            }

                            break;
                        }

                    case "R2010":
                        Error("R2010 ainda não implementado nesta versão.");
                        return;

                    default:
                        Error($"Tipo de evento/aba não suportado: {eventType}. Use R4010, R4020 ou R1000.");
                        return;
                }

                Info($"Concluído. Sucesso={ok} | Falhas={fail}");

                if (!chkAssinarEnviar.Checked)
                {
                    Success("Geração finalizada sem assinatura/envio.");
                    return;
                }

                if (ok == 0)
                    throw new InvalidOperationException("Sem eventos no lote (nenhuma assinatura concluída).");

                var (tpInsc, nrInsc) = loteBuilder.FirstContrib();
                var batchXml = loteBuilder.BuildXml(tpInsc, nrInsc);
                var batchPath = Path.Combine(runDir, "lote.xml");
                File.WriteAllText(batchPath, batchXml, new UTF8Encoding(false));
                Success($"LOTE criado: {batchPath}");

                _producao = producao;
                var protocolo = await ReinfRestClient.EnviarAsync(batchXml, _cert!, producao, this);
                _lastProtocolo = protocolo;
                _lastRunOutDir = runDir;

                Success($"ENVIADO. Protocolo: {protocolo}");

                var retorno = await ReinfRestClient.ConsultarAsync(protocolo, _cert!, producao, this);
                var retPath = Path.Combine(runDir, $"retorno_{protocolo}.xml");
                File.WriteAllText(retPath, retorno, Encoding.UTF8);
                Success($"CONSULTA salva: {retPath}");
                Info(ResumoConsulta(retorno));
            }
            catch (Exception ex)
            {
                Error("Falha: " + ex.Message);
                Error(ex.ToString());
            }
            finally
            {
                btnGerar.Enabled = btnExcel.Enabled = btnOut.Enabled = btnPfx.Enabled = true;

                if (!string.IsNullOrWhiteSpace(runDir) && Directory.Exists(runDir))
                {
                    System.Diagnostics.Process.Start(
                        new System.Diagnostics.ProcessStartInfo("explorer", runDir) { UseShellExecute = true }
                    );
                }
            }
        }

        private static bool ContainsSignatureInsideEvent(string finalXml)
        {
            try
            {
                var doc = new XmlDocument { PreserveWhitespace = true };
                doc.LoadXml(finalXml);
                var evt = doc.SelectSingleNode("/*[local-name()='Reinf']/*[starts-with(local-name(),'evt')]") as XmlElement;
                if (evt is null) return false;

                var sig = evt.SelectSingleNode("./*[local-name()='Signature' and namespace-uri()='http://www.w3.org/2000/09/xmldsig#']");
                return sig != null;
            }
            catch { return false; }
        }

        private async void btnConsultar_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrWhiteSpace(_lastProtocolo))
                {
                    Warn("Sem protocolo em memória. Gere/envie um lote primeiro.");
                    return;
                }
                if (_cert == null)
                {
                    if (!File.Exists(txtPfx.Text) || string.IsNullOrEmpty(txtPwd.Text))
                    {
                        Warn("Informe .pfx e senha para consultar.");
                        return;
                    }
                    _cert = ReinfXmlSigner.LoadPfx(txtPfx.Text, txtPwd.Text);
                }

                Info($"Consultando protocolo: {_lastProtocolo}");
                var xml = await ReinfRestClient.ConsultarAsync(_lastProtocolo!, _cert!, _producao, this);

                var outDir = _lastRunOutDir ?? (Directory.Exists(txtOut.Text) ? txtOut.Text : AppContext.BaseDirectory);
                var path = Path.Combine(outDir, $"retorno_{_lastProtocolo}_consulta_{DateTime.Now:yyyyMMdd_HHmmss}.xml");
                File.WriteAllText(path, xml, Encoding.UTF8);
                Success($"CONSULTA salva: {path}");
                Info(ResumoConsulta(xml));
            }
            catch (Exception ex)
            {
                Error("Falha na consulta: " + ex.Message);
            }
        }

        private string ResumoConsulta(string xml)
        {
            try
            {
                var doc = new XmlDocument();
                doc.LoadXml(xml);

                var nsm = new XmlNamespaceManager(doc.NameTable);
                string Val(string xp) => doc.SelectSingleNode(xp, nsm)?.InnerText?.Trim() ?? "";

                var cd = Val("//*[local-name()='cdResposta']");
                var ds = Val("//*[local-name()='descResposta']");
                var sb = new StringBuilder();
                sb.AppendLine($"Status do lote: {cd} - {ds}");

                var eventos = doc.SelectNodes("//*[local-name()='retornoEvento' or local-name()='evento']");
                if (eventos != null)
                {
                    foreach (XmlElement ev in eventos)
                    {
                        var id = ev.GetAttribute("Id");
                        if (string.IsNullOrEmpty(id)) id = ev.GetAttribute("id");
                        var sc = ev.SelectSingleNode(".//*[local-name()='cdResposta' or local-name()='cdRetorno']")?.InnerText?.Trim();
                        var sd = ev.SelectSingleNode(".//*[local-name()='descResposta' or local-name()='descRetorno']")?.InnerText?.Trim();
                        if (!string.IsNullOrWhiteSpace(sc) || !string.IsNullOrWhiteSpace(sd))
                            sb.AppendLine($" - {id}: {sc} - {sd}");
                    }
                }
                return sb.ToString();
            }
            catch { return "Não foi possível resumir o retorno."; }
        }

        // === Botões extras ===
        private void btnCopiarLog_Click(object sender, EventArgs e)
        {
            try
            {
                Clipboard.SetText(rtbLog.Text);
                Success("Log copiado para a área de transferência.");
            }
            catch (Exception ex)
            {
                Error("Não foi possível copiar o log: " + ex.Message);
            }
        }

        private void btnLimparLog_Click(object sender, EventArgs e)
        {
            rtbLog.Clear();
        }

        private void txtAba_TextChanged(object sender, EventArgs e) { }
        private void button1_Click(object sender, EventArgs e) { }

        private void btnAjuda_Click(object sender, EventArgs e)
        {
            var nl = Environment.NewLine;
            var msg =
                "O que este aplicativo faz" + nl +
                "• Lê sua planilha e gera os arquivos do REINF (R-1000, R-4010, R-4020)." + nl +
                "• Se quiser, assina com seu certificado (.pfx) e envia para a Receita." + nl +
                "• Mostra o andamento no painel de LOG e salva os retornos." + nl +
                nl +
                "Como usar (passo a passo)" + nl +
                "1) Clique em “Planilha…” e escolha o arquivo Excel." + nl +
                "2) Em “Saída…”, escolha a pasta onde quer salvar os arquivos." + nl +
                "3) Selecione o Ambiente: Homologação (teste) ou Produção." + nl +
                "4) Escolha o Evento (aba correspondente na planilha)." + nl +
                "5) (Opcional) Para assinar e enviar: selecione o .pfx e informe a senha." + nl +
                "6) Clique em “Gerar Assinatura” e acompanhe o LOG." + nl +
                nl +
                "Sobre a planilha" + nl +
                "• Cada aba (R1000/R4010/R4020) pode ter várias linhas; cada linha vira um evento." + nl +
                "• Campos obrigatórios variam por evento; siga a aba de instruções." + nl +
                nl +
                "Arquivos gerados" + nl +
                "• XML gerado, XML assinado, lote.xml e retornos (retorno_*.xml) na pasta escolhida." + nl +
                nl +
                "Erros comuns" + nl +
                "• Sem R-1000 vigente para o CNPJ; duplicidade do mesmo período/beneficiário/estabelecimento; certificado inválido." + nl +
                nl +
                "Precisa de ajuda?" + nl +
                "• Copie o LOG e envie ao time fiscal.";

            MessageBox.Show(this, msg, "Ajuda / Como usar", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }
    }
}
