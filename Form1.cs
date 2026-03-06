using REINFSignerPedroV2.Batch;
using REINFSignerPedroV2.Core;
using REINFSignerPedroV2.Excel;
using REINFSignerPedroV2.Signing;
using REINFSignerPedroV2.Transport;
using REINFSignerPedroV2.Xml;
using System.Runtime.InteropServices;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Xml;
using ClosedXML.Excel;



using DocumentFormat.OpenXml.Drawing.Diagrams;
using REINFSignerPedroV2.Batch;
using REINFSignerPedroV2.Core;
using REINFSignerPedroV2.Excel;
using REINFSignerPedroV2.Signing;
using REINFSignerPedroV2.Transport;
using REINFSignerPedroV2.Xml; // XmlBuilder4010 / XmlBuilder4020 / XmlBuilderR1000 / XmlBuilder2010
using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using System.Windows.Forms;
using System.Xml;
using System.Runtime.InteropServices;
using System.Drawing.Text;

namespace REINFSignerPedroV2
{
    public partial class Form1 : Form, IAppLogger
    {
        private X509Certificate2? _cert;
        private bool _producao;
        private string? _lastProtocolo;
        private string? _lastRunOutDir;

        // Dropdown de eventos (sem designer)
        //private ComboBox cmbAba;

        // --- Liga/desliga detalhes técnicos (DEBUG) na UI ---
        private readonly bool _showDebug = true;

        // === Preferências de salvamento (padrão: gerar o mínimo possível) ===
        private bool _saveUnsignedXml = false;      // XML "cru" por evento
        private bool _saveSignedXml = false;        // XML assinado por evento
        private bool _saveInterimConsulta = false;  // retornos intermediários (status = 1)

        // === Consulta automática ===
        private readonly System.Windows.Forms.Timer _pollTimer;
        private bool _autoPolling = false;
        private bool _pollBusy = false;            // evita reentrância no Tick
        private const int POLL_INTERVAL_MS = 1000; // 1s

        // Deduplicação por ambiente
        private readonly DedupStore _dedupHom = new(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "REINFSignerPedroV2", "dedup_homolog.json"));

        private readonly DedupStore _dedupProd = new(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "REINFSignerPedroV2", "dedup_producao.json"));



        // ─────────────────────────────────────────────────────────────
        // BLOCO 1 — Adicionar campos privados (junto com _dedupHom / _dedupProd)
        // Localização: após "_dedupProd = new(...)" na classe Form1
        // ─────────────────────────────────────────────────────────────

        // ReceiptStores — armazenam nrRecibo por ambiente
        private readonly ReceiptStore _receiptHom = new(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "REINFSignerPedroV2", "receipts_homolog.json"));

        private readonly ReceiptStore _receiptProd = new(
            Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.ApplicationData),
                "REINFSignerPedroV2", "receipts_producao.json"));

        private ReceiptStore CurrentReceipts => _producao ? _receiptProd : _receiptHom;

        // Modo de operação



        // chaves pendentes (antes usávamos para commit no autopoll de um lote só)
        private readonly List<string> _pendingKeysToCommit = new();
        private List<(string key, int rowNumber, string evtId)> _pendingReceiptsToCommit = new();
        // tipo do evento pendente no polling (R4010, R4020, etc.)
        private string _pendingEventType = "R4010";
        // ===== ProgressBar helpers =====
        [DllImport("user32.dll", CharSet = CharSet.Auto)]
        private static extern IntPtr SendMessage(IntPtr hWnd, uint Msg, IntPtr wParam, IntPtr lParam);
        private const uint PBM_SETSTATE = 0x0410; // verde=1, vermelho=2, amarelo=3
        private enum ProgressState { Normal = 1, Error = 2, Paused = 3 } // Win7+


        //CONTADOR DE LINHAS PARA PINTURA
        //public int ExcelRow { get; set; } 

        private DedupStore CurrentDedup => _producao ? _dedupProd : _dedupHom;

        private void ProgressStart()
        {
            try
            {
                progressBar1.Visible = true;
                progressBar1.Style = ProgressBarStyle.Marquee;
                progressBar1.MarqueeAnimationSpeed = 30;
                progressBar1.Value = 0;
                SendMessage(progressBar1.Handle, PBM_SETSTATE, (IntPtr)ProgressState.Paused, IntPtr.Zero);
            }
            catch { }
        }
        private void ProgressSuccess()
        {
            try
            {
                progressBar1.Style = ProgressBarStyle.Continuous;
                progressBar1.MarqueeAnimationSpeed = 0;
                progressBar1.Value = 100;
                SendMessage(progressBar1.Handle, PBM_SETSTATE, (IntPtr)ProgressState.Normal, IntPtr.Zero);
            }
            catch { }
        }
        private void ProgressError()
        {
            try
            {
                progressBar1.Style = ProgressBarStyle.Continuous;
                progressBar1.MarqueeAnimationSpeed = 0;
                progressBar1.Value = 100;
                SendMessage(progressBar1.Handle, PBM_SETSTATE, (IntPtr)ProgressState.Error, IntPtr.Zero);
            }
            catch { }
        }
        private void ProgressReset()
        {
            try
            {
                progressBar1.Visible = true;
                progressBar1.Style = ProgressBarStyle.Blocks;
                progressBar1.MarqueeAnimationSpeed = 0;
                progressBar1.Value = 0;
            }
            catch { }
        }



        public Form1()
        {
            InitializeComponent();

            // defaults
            txtOut.Text = Path.Combine(AppContext.BaseDirectory, "out");
            cmbAmb.Items.AddRange(new object[] { "Homologação", "Produção" });
            cmbAmb.SelectedIndex = 0;
            rtbLog.Font = new Font("Consolas", 10f);

            try { progressBar1.Visible = true; } catch { }

            // dropdown de eventos
            //cmbAba = new ComboBox { DropDownStyle = ComboBoxStyle.DropDownList };
            //cmbAba.Items.AddRange(new object[] {
            //    "R4010 - Beneficiário Pessoa Física",
            //    "R4020 - Pagamentos Pessoa Jurídica",
            //    "R2010 - Serviços Tomados (CPRB)",
            //    "R1000 - Cadastro de Contribuinte",
            //});
            //cmbAba.SelectedIndex = 0;

            //// posiciona no lugar do txtAba
            //cmbAba.SetBounds(txtAba.Left, txtAba.Top, txtAba.Width, txtAba.Height);
            //this.Controls.Add(cmbAba);
            //txtAba.Visible = false;

            // timer do autopoll
            _pollTimer = new System.Windows.Forms.Timer { Interval = POLL_INTERVAL_MS };
            _pollTimer.Tick += PollTimer_Tick;
        }

        private void OpenOutFolderIfExists()
        {
            try
            {
                var outDir = _lastRunOutDir ?? (Directory.Exists(txtOut.Text) ? txtOut.Text : AppContext.BaseDirectory);
                if (!string.IsNullOrWhiteSpace(outDir) && Directory.Exists(outDir))
                {
                    System.Diagnostics.Process.Start(
                        new System.Diagnostics.ProcessStartInfo("explorer", outDir) { UseShellExecute = true }
                    );
                }
            }
            catch { }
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
                case "R2010":
                    return key;
                default:
                    return "R4010";
            }
        }

        // ===== logger visual simples =====
        public void Info(string msg) => Write(msg, Color.Black, "ℹ️");
        public void Warn(string msg) => Write(msg, Color.RoyalBlue, "📣");
        public void Error(string msg) => Write(msg, Color.Firebrick, "❌");
        public void Success(string msg) => Write(msg, Color.ForestGreen, "✅");
        public void Debug(string msg) { if (_showDebug) Write(msg, Color.DimGray, "🔎"); }

        private static string ShortPath(string p) =>
            string.IsNullOrWhiteSpace(p) ? "" : System.IO.Path.GetFileName(p);

        private static string ShortThumb(string? th) =>
            string.IsNullOrWhiteSpace(th) ? "" : (th!.Length <= 10 ? th : $"{th.Substring(0, 4)}…{th.Substring(th.Length - 4)}");


        private static string SlugFile(string? s)
        {
            if (string.IsNullOrWhiteSpace(s)) return "sem-grupo";
            var invalid = System.IO.Path.GetInvalidFileNameChars();
            var arr = s.Trim().Select(ch => invalid.Contains(ch) ? '-' : ch).ToArray();
            var cleaned = new string(arr);
            return string.IsNullOrWhiteSpace(cleaned) ? "sem-grupo" : cleaned;
        }


        private static string CleanForUi(string s)
        {
            if (string.IsNullOrEmpty(s)) return "";
            s = s.Replace('\u00A0', ' ').Replace("\u200B", "").Trim();

            // UI friendly: encurta payloads enormes
            if (s.Length > 800)
            {
                var head = s[..Math.Min(450, s.Length)];
                var tail = s[^Math.Min(250, s.Length)..];
                s = head + Environment.NewLine + "… (conteúdo encurtado) …" + Environment.NewLine + tail;
            }
            return s;
        }

        private void Write(string msg, Color color, string icon)
        {
            if (InvokeRequired) { BeginInvoke(new Action<string, Color, string>(Write), msg, color, icon); return; }
            var ts = DateTime.Now.ToString("HH:mm");
            rtbLog.SelectionColor = color;
            rtbLog.AppendText($"[{ts}] {icon} {CleanForUi(msg)}{Environment.NewLine}");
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

        // ========== FLUSH & SEND (por lote) ==========
        private async System.Threading.Tasks.Task FlushBatchAsync(
            BatchBuilder loteBuilder,
            List<string> keysForBatch,
            string runDir,
            bool producao,
            int batchIndex,
            List<(string key, int rowNumber, string evtId)>? pendingReceipts = null,
            bool isRetificacao = false,
            string eventType = "R4010")
        {
            if (keysForBatch == null || keysForBatch.Count == 0) return;

            var suffix = isRetificacao ? "_RET" : "";

            // LOTE -> XML
            var (tpInsc, nrInsc) = loteBuilder.FirstContrib();
            var batchXml = loteBuilder.BuildXml(tpInsc, nrInsc);
            var batchPath = Path.Combine(runDir, $"lote{suffix}_{batchIndex:00}.xml");
            File.WriteAllText(batchPath, batchXml, new UTF8Encoding(false));
            Success($"Lote #{batchIndex:00}{suffix} criado: {ShortPath(batchPath)}");

            _producao = producao;
            var protocolo = await ReinfRestClient.EnviarAsync(batchXml, _cert!, producao, this);
            _lastProtocolo = protocolo;
            _lastRunOutDir = runDir;
            Success($"ENVIADO (lote #{batchIndex:00}{suffix}). Protocolo: {protocolo}");

            // Consulta imediata
            var retorno = await ReinfRestClient.ConsultarAsync(protocolo, _cert!, producao, this);
            var ehFinal = IsFinalLoteStatus(retorno, out var desc1);

            if (!ehFinal && _saveInterimConsulta)
            {
                var retPathI = Path.Combine(runDir, $"retorno_{protocolo}_l{batchIndex:00}_interim.xml");
                File.WriteAllText(retPathI, retorno, Encoding.UTF8);
                Info($"Consulta intermediária salva (lote #{batchIndex:00}): {ShortPath(retPathI)}");
            }

            if (ehFinal)
            {
                var retPathF = Path.Combine(runDir, $"retorno_{protocolo}_l{batchIndex:00}_final.xml");
                File.WriteAllText(retPathF, retorno, Encoding.UTF8);
                Success($"Consulta final salva (lote #{batchIndex:00}): {ShortPath(retPathF)}");
                Info(ResumoConsulta(retorno));

                // Commit dedup
                if (!isRetificacao)
                    CurrentDedup.AddMany(keysForBatch);

                // ── Salvar recibos individuais ──────────────────────────────
                CommitReceipts(retorno, pendingReceipts, isRetificacao, eventType);
                // ────────────────────────────────────────────────────────────

                keysForBatch.Clear();
            }
            else
            {
                Info($"Lote #{batchIndex:00} em processamento ({desc1}). Iniciando consulta automática a cada 1s…");

                // Guarda para o polling usar quando o lote finalizar
                if (pendingReceipts != null)
                {
                    _pendingReceiptsToCommit.AddRange(pendingReceipts);
                    _pendingEventType = eventType;
                }
                if (keysForBatch != null)
                    _pendingKeysToCommit.AddRange(keysForBatch);

                StartPolling();
            }
        }

        /// <summary>
        /// Parseia o XML de retorno e persiste os nrRecibo individuais no ReceiptStore.
        /// Se pendingReceipts contiver o rowNumber, também grava na coluna I da planilha.
        /// </summary>
        private void CommitReceipts(
            string retornoXml,
            List<(string key, int rowNumber, string evtId)>? pendingReceipts,
            bool isRetificacao,
            string eventType = "R4010")
        {
            if (pendingReceipts == null || pendingReceipts.Count == 0) return;

            try
            {
                // evtId → nrRecibo do retorno
                var reciboMap = ReceiptParser.ExtractRecibos(retornoXml);

                if (reciboMap.Count == 0)
                {
                    Warn("Retorno não continha nrRecibo por evento. Os recibos não foram salvos automaticamente.");
                    Warn("➡️ Para retificação futura, preencha a coluna I manualmente com o nrRecibo do eCAC.");
                    return;
                }

                var pairs = new List<(string key, string nrRecibo)>();

                foreach (var (key, rowNumber, evtId) in pendingReceipts)
                {
                    if (!reciboMap.TryGetValue(evtId, out var nrRecibo) || string.IsNullOrWhiteSpace(nrRecibo))
                    {
                        Debug($"Recibo não encontrado no retorno para evtId={evtId}");
                        continue;
                    }

                    pairs.Add((key, nrRecibo));

                    // Grava sempre na planilha (ENVIAR, ALTERAR e EXCLUIR).
                    // Para ALTERAR o novo nrRecibo substitui o anterior — é o recibo
                    // que a Receita exige em qualquer operação futura sobre o mesmo evento.
                    if (File.Exists(txtExcel.Text))
                    {
                        try
                        {
                            if (eventType == "R4020")
                                ExcelReader4020.WriteRecibo(txtExcel.Text, "R4020", rowNumber, nrRecibo);
                            else if (eventType == "R2010")
                                ExcelReader2010.WriteRecibo(txtExcel.Text, "R-2010", rowNumber, nrRecibo);
                            else
                                ExcelReader4010.WriteRecibo(txtExcel.Text, "R4010", rowNumber, nrRecibo);
                            var sufixo = isRetificacao ? " (recibo atualizado na planilha)" : "";
                            Success($"✅ Recibo gravado na planilha linha {rowNumber}: {nrRecibo}{sufixo}");
                        }
                        catch (Exception exWrite)
                        {
                            Warn($"Não foi possível gravar recibo na planilha (linha {rowNumber}): {exWrite.Message}");
                        }
                    }
                }

                CurrentReceipts.SetMany(pairs);
                Info($"{pairs.Count} recibo(s) persistido(s) no ReceiptStore.");
            }
            catch (Exception ex)
            {
                Warn($"Falha ao salvar recibos: {ex.Message}");
                Debug(ex.ToString());
            }
        }

        private async void btnGerar_Click(object sender, EventArgs e)
        {
            string? runDir = null;

            var seenThisRun = new HashSet<string>(StringComparer.Ordinal);
            _pendingKeysToCommit.Clear();

            try
            {
                btnGerar.Enabled = btnExcel.Enabled = btnOut.Enabled = btnPfx.Enabled = false;
                rtbLog.Clear();
                ProgressStart();

                if (!File.Exists(txtExcel.Text))
                {
                    Warn("Selecione uma planilha válida.");
                    ProgressError();
                    return;
                }
                if (string.IsNullOrWhiteSpace(txtAba.Text))
                    txtAba.Text = "R4010";

                if (!Directory.Exists(txtOut.Text))
                    Directory.CreateDirectory(txtOut.Text);

                bool producao = (cmbAmb.SelectedIndex == 1);
                var dedup = producao ? _dedupProd : _dedupHom;
                Info($"Ambiente: {(producao ? "Produção" : "Homologação")} • Dedup: {(producao ? "produção" : "homologação")}");

                var eventType = ToEventKey((cmbAba.SelectedItem as string) ?? txtAba.Text);

                Info($"Planilha: {ShortPath(txtExcel.Text)} • Evento: {eventType}");

                // CONFIRMAÇÃO EM PRODUÇÃO
                if (producao && chkAssinarEnviar.Checked)
                {
                    var confirmMsg =
                        "⚠️ Você selecionou o ambiente **PRODUÇÃO** e marcou **Assinar e Enviar**.\n\n" +
                        "Tem certeza que deseja prosseguir com a assinatura e o envio para a Receita Federal?";
                    var result = MessageBox.Show(
                        this,
                        confirmMsg,
                        "Confirmação – Envio em PRODUÇÃO",
                        MessageBoxButtons.YesNo,
                        MessageBoxIcon.Warning,
                        MessageBoxDefaultButton.Button2
                    );
                    if (result != DialogResult.Yes)
                    {
                        Warn("Operação cancelada pelo usuário (produção).");
                        ProgressReset();
                        return;
                    }
                }

                runDir = Path.Combine(txtOut.Text, DateTime.Now.ToString("yyyyMMdd_HHmmss"));
                Directory.CreateDirectory(runDir);

                int ok = 0, fail = 0;

                switch (eventType)
                {
                    // ========================= R4010 =========================
                    // ═══════════════════════════════════════════════════════════════════════════
                    //  CASE R4010 — cole este bloco dentro do switch(eventType) em Form1.cs
                    //  substituindo o case "R4010" existente integralmente.
                    //
                    //  Mudanças em relação à versão anterior:
                    //   • Removido ModoRetificacao / chkRetificar — a intenção vem da coluna J
                    //   • Lógica unificada: uma única passagem por linha, switch em r.Acao
                    //   • ALTERAR  → Build(..., indRetif=2, nrRecibo=r.NrRecibo)
                    //   • EXCLUIR  → BuildR9000(...)
                    //   • ""       → Build(..., indRetif=1)  [normal, comportamento original]
                    //   • Dry Run detalhado quando chkAssinarEnviar está desmarcado
                    // ═══════════════════════════════════════════════════════════════════════════

                    case "R4010":
                        {
                            const int MAX_PER_BATCH = 50;
                            Warn("Antes do R-4010, garanta que há um R-1000 vigente para o CNPJ (iniValid ≤ perApur).");

                            var rows = ExcelReader4010.Load(txtExcel.Text, "R4010", this).ToList();
                            Success($"Planilha lida. Linhas válidas: {rows.Count}");

                            // ── Sumário de pré-processamento ───────────────────────────────────────
                            {
                                int cntEnviar  = rows.Count(rr => rr.Acao == ExcelReader4010.ACAO_ENVIAR);
                                int cntAlterar = rows.Count(rr => rr.Acao == ExcelReader4010.ACAO_ALTERAR);
                                int cntExcluir = rows.Count(rr => rr.Acao == ExcelReader4010.ACAO_EXCLUIR);
                                Info($"🔍 Checkout do Lote: {cntEnviar} Novos Envios, {cntAlterar} Alterações, " +
                                     $"{cntExcluir} Exclusões detectadas. Iniciando transmissão...");
                            }

                            // ── Modo ──────────────────────────────────────────────────────────────
                            bool isDryRun = !chkAssinarEnviar.Checked;
                            if (isDryRun)
                            {
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                                Info("🔍 DRY RUN — nenhum dado será enviado.");
                                Info("   Revise o resumo abaixo antes de marcar");
                                Info("   'Assinar e Enviar' e executar de verdade.");
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                            }

                            // Contadores para Dry Run
                            int dryNormal = 0, dryAlterar = 0, dryExcluir = 0, dryErros = 0;

                            // ── Mapa R-1000 (vigência) ─────────────────────────────────────────────
                            var r1000Map = new Dictionary<string, string>(StringComparer.Ordinal);
                            try
                            {
                                var r1000Rows = ExcelReaderR1000.Load(txtExcel.Text, "R1000", this).ToList();
                                foreach (var rr in r1000Rows)
                                {
                                    var cnpj = ParseUtil.OnlyDigits(rr.CNPJ);
                                    if (string.IsNullOrWhiteSpace(cnpj) ||
                                        !(cnpj.Length == 8 || cnpj.Length == 14)) continue;
                                    var ini = ParseUtil.ToYearMonth(rr.IniValid);
                                    if (string.IsNullOrWhiteSpace(ini) || ini.Length != 7) continue;
                                    if (!r1000Map.TryGetValue(cnpj, out var cur) ||
                                        string.CompareOrdinal(ini, cur) < 0)
                                        r1000Map[cnpj] = ini;
                                }
                                Info($"R-1000 mapeados: {r1000Map.Count} CNPJ(s).");
                            }
                            catch (Exception ex)
                            {
                                Warn("Não foi possível ler a aba R1000. Prosseguindo. Detalhe: " + ex.Message);
                            }

                            int idx = 0, batchIndex = 0, currentBatchCount = 0;
                            var keysForBatch = new List<string>();
                            var pendingReceipts = new List<(string key, int rowNumber, string evtId)>();
                            var loteBuilder = new BatchBuilder();

                            foreach (var r in rows)
                            {
                                idx++;
                                int excelRow = idx + 1;   // linha 2 = primeira de dados

                                try
                                {
                                    // ── Validações comuns ──────────────────────────────────────────
                                    var cnpjContrib = ParseUtil.OnlyDigits(r.CnpjContrib);
                                    if (string.IsNullOrWhiteSpace(cnpjContrib) ||
                                        !(cnpjContrib.Length == 8 || cnpjContrib.Length == 14))
                                        throw new Exception("CnpjContrib inválido (esperado 8 ou 14 dígitos).");

                                    var perApurYM = ParseUtil.ToYearMonth(r.PerApur);
                                    if (string.IsNullOrWhiteSpace(perApurYM) || perApurYM.Length != 7)
                                        throw new Exception("perApur inválido (esperado YYYY-MM).");

                                    if (r1000Map.Count > 0)
                                    {
                                        if (!r1000Map.TryGetValue(cnpjContrib, out var iniValid) ||
                                            string.IsNullOrWhiteSpace(iniValid))
                                            throw new Exception($"não há R-1000 vigente para {cnpjContrib}.");
                                        if (string.CompareOrdinal(iniValid, perApurYM) > 0)
                                            throw new Exception(
                                                $"R-1000 iniValid={iniValid} é posterior a perApur={perApurYM}.");
                                    }

                                    var key = EventKeys.Key4010(r);
                                    byte tpAmb = (byte)(producao ? 1 : 2);

                                    // ── Validações específicas por ação ────────────────────────────
                                    if (r.Acao == ExcelReader4010.ACAO_ALTERAR ||
                                        r.Acao == ExcelReader4010.ACAO_EXCLUIR)
                                    {
                                        // Retificação e exclusão sempre precisam de nrRecibo
                                        var nrRecibo = r.NrRecibo;
                                        if (string.IsNullOrWhiteSpace(nrRecibo))
                                            nrRecibo = CurrentReceipts.GetRecibo(key);

                                        if (string.IsNullOrWhiteSpace(nrRecibo))
                                            throw new Exception(
                                                $"Ação={r.Acao} mas nrRecibo ausente. " +
                                                "(ALTERAR e EXCLUIR exigem o recibo do envio original na coluna I) — " +
                                                "Preencha a coluna I com o recibo do envio original, " +
                                                "ou envie no modo normal primeiro para a tool salvar o recibo.");
                                    }
                                    else if (r.Acao != ExcelReader4010.ACAO_ENVIAR)
                                    {
                                        // Valor desconhecido na coluna J (reader deveria ter rejeitado, mas defesa)
                                        throw new Exception(
                                            $"Coluna J (Ação) contém valor inesperado: '{r.Acao}'. " +
                                            "Use ENVIAR, ALTERAR ou EXCLUIR.");
                                    }

                                    // ── DRY RUN ────────────────────────────────────────────────────
                                    if (isDryRun)
                                    {
                                        var cpfMask = r.CpfBenef.Length >= 11
                                            ? $"{r.CpfBenef[..3]}...{r.CpfBenef[^2..]}"
                                            : r.CpfBenef;

                                        switch (r.Acao)
                                        {
                                            case ExcelReader4010.ACAO_ALTERAR:
                                                Info($"[DRY RUN] L{excelRow}: ALTERAR | " +
                                                     $"CPF={cpfMask} | perApur={r.PerApur} | " +
                                                     $"vlrRend={r.VlrRend} | natRend={r.NatRend} | " +
                                                     $"nrRecibo={r.NrRecibo}");
                                                dryAlterar++;
                                                break;

                                            case ExcelReader4010.ACAO_EXCLUIR:
                                                Warn($"[DRY RUN] L{excelRow}: EXCLUIR ⚠ | " +
                                                     $"CPF={cpfMask} | perApur={r.PerApur} | " +
                                                     $"nrRecibo={r.NrRecibo}");
                                                dryExcluir++;
                                                break;

                                            case ExcelReader4010.ACAO_ENVIAR:
                                                if (dedup.Contains(key))
                                                    Info($"[DRY RUN] L{excelRow}: ENVIAR (já enviado — seria ignorado) | " +
                                                         $"CPF={cpfMask} | perApur={r.PerApur}");
                                                else
                                                    Info($"[DRY RUN] L{excelRow}: ENVIAR | " +
                                                         $"CPF={cpfMask} | perApur={r.PerApur} | " +
                                                         $"vlrRend={r.VlrRend} | natRend={r.NatRend}");
                                                dryNormal++;
                                                break;
                                        }
                                        ok++;
                                        continue;
                                    }

                                    // ── ENVIO REAL ─────────────────────────────────────────────────

                                    // Deduplicação: envio normal respeita o store; ações de retificação não
                                    bool isRetifAction = r.Acao == ExcelReader4010.ACAO_ALTERAR ||
                                                         r.Acao == ExcelReader4010.ACAO_EXCLUIR;

                                    if (!isRetifAction)
                                    {
                                        if (seenThisRun.Contains(key))
                                        {
                                            Warn($"Linha {idx}: duplicado nesta execução. Ignorado.");
                                            continue;
                                        }
                                        if (dedup.Contains(key))
                                        {
                                            Warn($"Linha {idx}: evento já enviado anteriormente. Ignorado.");
                                            continue;
                                        }
                                    }
                                    seenThisRun.Add(key);

                                    // Prepara certificado (uma única vez)
                                    if (!File.Exists(txtPfx.Text)) { Error("Informe o .pfx para assinar."); ProgressError(); return; }
                                    if (string.IsNullOrEmpty(txtPwd.Text)) { Error("Informe a senha do .pfx."); ProgressError(); return; }
                                    _cert ??= ReinfXmlSigner.LoadPfx(txtPfx.Text, txtPwd.Text);

                                    // ── Gera XML conforme a ação ───────────────────────────────────
                                    string unsignedXml;
                                    string baseName;
                                    string evtId;
                                    bool isExclusao = false;

                                    switch (r.Acao)
                                    {
                                        // ── ALTERAR: retificação indRetif=2 ───────────────────────
                                        case ExcelReader4010.ACAO_ALTERAR:
                                            {
                                                Info($"📦 [R-4010] Gerando XML para Beneficiário: {r.CpfBenef} | Ação: ALTERAR | Itens: 1");
                                                var nrRecibo = string.IsNullOrWhiteSpace(r.NrRecibo)
                                                    ? CurrentReceipts.GetRecibo(key)!
                                                    : r.NrRecibo;

                                                var built = XmlBuilder4010.Build(r, tpAmb, indRetif: 2, nrRecibo: nrRecibo);
                                                unsignedXml = XmlBuilder4010.Serialize(built.Reinf);
                                                evtId = built.Id;
                                                baseName = $"R4010_ALTERAR_{built.NrInsc}_{built.PerApur}" +
                                                              $"_{ParseUtil.OnlyDigits(r.CpfBenef)}_{idx}.xml";
                                                break;
                                            }

                                        // ── EXCLUIR: evento R-9000 ─────────────────────────────────
                                        case ExcelReader4010.ACAO_EXCLUIR:
                                            {
                                                Info($"📦 [R-9000←R-4010] Gerando XML de exclusão para Beneficiário: {r.CpfBenef} | Ação: EXCLUIR | Itens: 1");
                                                var nrRecibo = string.IsNullOrWhiteSpace(r.NrRecibo)
                                                    ? CurrentReceipts.GetRecibo(key)!
                                                    : r.NrRecibo;

                                                var (xml9000, id9000) = XmlBuilder4010.BuildR9000(
                                                    cnpjContrib, nrRecibo, perApurYM, tpAmb);
                                                unsignedXml = xml9000;
                                                evtId = id9000;
                                                baseName = $"R9000_EXCLUIR_{cnpjContrib}_{perApurYM}" +
                                                              $"_{ParseUtil.OnlyDigits(r.CpfBenef)}_{idx}.xml";
                                                isExclusao = true;
                                                break;
                                            }

                                        // ── ENVIAR: inclusão original indRetif=1 ──────────────────
                                        case ExcelReader4010.ACAO_ENVIAR:
                                            {
                                                Info($"📦 [R-4010] Gerando XML para Beneficiário: {r.CpfBenef} | Ação: ENVIAR | Itens: 1");
                                                var built = XmlBuilder4010.Build(r, tpAmb);
                                                unsignedXml = XmlBuilder4010.Serialize(built.Reinf);
                                                evtId = built.Id;
                                                baseName = $"R4010_{built.NrInsc}_{built.PerApur}" +
                                                              $"_{ParseUtil.OnlyDigits(r.CpfBenef)}_{idx}.xml";
                                                break;
                                            }

                                        default:
                                            throw new Exception(
                                                $"Ação inesperada '{r.Acao}' na linha {excelRow}. " +
                                                "Use ENVIAR, ALTERAR ou EXCLUIR.");
                                    }

                                    // Salva XML não-assinado (opcional)
                                    var outPath = Path.Combine(runDir, baseName);
                                    if (_saveUnsignedXml)
                                        File.WriteAllText(outPath, unsignedXml, new UTF8Encoding(false));
                                    else
                                        Info($"Gerado: {baseName} (não salvo — preferências)");

                                    // Assina
                                    Info($"Certificado: e-CNPJ • Thumb {ShortThumb(_cert.Thumbprint)}");
                                    var finalXml = isExclusao
                                        ? ReinfXmlSigner.SignR9000(unsignedXml, _cert)
                                        : ReinfXmlSigner.SignAtRoot(unsignedXml, _cert);
                                    var okLocal = ReinfXmlSigner.VerifyLocal(finalXml, out var algos);
                                    Debug($"Verificação local = {okLocal}; C14N={algos.canon}");

                                    if (!isExclusao)
                                    {
                                        // Debug de digest só faz sentido para eventos R-4010 (schema conhecido)
                                        if (ReinfXmlSigner.TryRecomputeDigestForDebug(finalXml, out var esp, out var calc))
                                            Debug($"Digest confere? {string.Equals(esp, calc)} | esp={esp} | calc={calc}");
                                    }

                                    if (_saveSignedXml)
                                    {
                                        var sp = Path.Combine(runDir,
                                            Path.GetFileNameWithoutExtension(outPath) + ".assinado.xml");
                                        File.WriteAllText(sp, finalXml, new UTF8Encoding(false));
                                        Success($"ASSINADO: {Path.GetFileName(sp)}");
                                    }
                                    else
                                    {
                                        Info("XML assinado (não salvo — preferências).");
                                    }

                                    // Adiciona ao lote
                                    loteBuilder.AddEvent(evtId, finalXml, 1, cnpjContrib);
                                    keysForBatch.Add(key);

                                    // Só salva recibo para inclusões/alterações (exclusão não tem recibo novo útil)
                                    if (!isExclusao)
                                        pendingReceipts.Add((key, excelRow, evtId));

                                    currentBatchCount++;
                                    ok++;

                                    // Flush quando atingir 50 eventos
                                    if (currentBatchCount >= MAX_PER_BATCH)
                                    {
                                        batchIndex++;
                                        await FlushBatchAsync(loteBuilder, keysForBatch, runDir, producao, batchIndex,
                                                              pendingReceipts, isRetificacao: isRetifAction);
                                        loteBuilder = new BatchBuilder();
                                        keysForBatch = new List<string>();
                                        pendingReceipts = new List<(string, int, string)>();
                                        currentBatchCount = 0;
                                    }
                                }
                                catch (Exception ex)
                                {
                                    fail++;
                                    if (isDryRun) dryErros++;
                                    Error($"Linha {idx} falhou: {ex.Message}");
                                    Debug(ex.ToString());
                                }
                            }

                            // Flush do último lote (apenas no envio real)
                            if (!isDryRun && currentBatchCount > 0)
                            {
                                batchIndex++;
                                bool hadRetif = rows.Any(rr =>
                                    rr.Acao == ExcelReader4010.ACAO_ALTERAR ||
                                    rr.Acao == ExcelReader4010.ACAO_EXCLUIR);
                                await FlushBatchAsync(loteBuilder, keysForBatch, runDir, producao, batchIndex,
                                                      pendingReceipts, isRetificacao: hadRetif);
                            }

                            // ── Resumo ─────────────────────────────────────────────────────────────
                            if (isDryRun)
                            {
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                                Info($"🔍 DRY RUN concluído:");
                                Info($"   • Inclusões normais : {dryNormal}");
                                Info($"   • ALTERAR           : {dryAlterar}");
                                Info($"   • EXCLUIR ⚠         : {dryExcluir}");
                                if (dryErros > 0)
                                    Error($"   • Erros que impediriam envio: {dryErros}  ← CORRIJA ANTES DE ENVIAR");
                                else
                                    Success("   • Nenhum erro encontrado. Pronto para envio real.");
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                            }
                            else
                            {
                                Success($"R-4010 finalizado. Lotes: {Math.Max(batchIndex, 0)} • " +
                                        $"Sucesso={ok} • Falhas={fail}");
                            }

                            break;
                        }

                    case "R4020":
                        {
                            const int MAX_EVENTS_PER_BATCH = 50;

                            Warn("Antes do R-4020, garanta que há um R-1000 vigente para o CNPJ (iniValid ≤ perApur).");

                            var rows = ExcelReader4020.Load(txtExcel.Text, "R4020", this).ToList();
                            Success($"Planilha lida. Linhas válidas: {rows.Count}");

                            // ── Sumário de pré-processamento ───────────────────────────────────────
                            {
                                int cntEnviar  = rows.Count(rr => rr.Acao == ExcelReader4020.ACAO_ENVIAR);
                                int cntAlterar = rows.Count(rr => rr.Acao == ExcelReader4020.ACAO_ALTERAR);
                                int cntExcluir = rows.Count(rr => rr.Acao == ExcelReader4020.ACAO_EXCLUIR);
                                Info($"🔍 Checkout do Lote: {cntEnviar} Novos Envios, {cntAlterar} Alterações, " +
                                     $"{cntExcluir} Exclusões detectadas. Iniciando transmissão...");

                                // Detecta ações mistas ENVIAR + ALTERAR para o mesmo Beneficiário
                                var gruposPorBenef = rows.GroupBy(rr => new
                                {
                                    Per   = ParseUtil.ToYearMonth(rr.PerApur),
                                    Estab = ParseUtil.OnlyDigits(rr.CnpjEstab),
                                    Benef = ParseUtil.OnlyDigits(rr.CnpjBenef)
                                });
                                bool temMisto = false;
                                foreach (var gb in gruposPorBenef)
                                {
                                    var acoes = gb.Select(rr => rr.Acao).Distinct().ToList();
                                    if (acoes.Contains(ExcelReader4020.ACAO_ENVIAR) &&
                                        (acoes.Contains(ExcelReader4020.ACAO_ALTERAR) ||
                                         acoes.Contains(ExcelReader4020.ACAO_EXCLUIR)))
                                    {
                                        Error($"Inconsistência detectada: Beneficiário {gb.Key.Benef} " +
                                              $"(per={gb.Key.Per} estab={gb.Key.Estab}) tem linhas mistas de " +
                                              $"ENVIAR e ALTERAR/EXCLUIR. Corrija a planilha antes de prosseguir.");
                                        temMisto = true;
                                    }
                                }
                                if (temMisto)
                                    throw new Exception("Abortado: Existem grupos com ações mistas (ENVIAR + ALTERAR/EXCLUIR). " +
                                                        "Revise os logs acima e corrija a planilha.");
                            }

                            // ── Modo ────────────────────────────────────────────────────────────
                            bool isDryRun = !chkAssinarEnviar.Checked;
                            if (isDryRun)
                            {
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                                Info("🔍 DRY RUN — nenhum dado será enviado.");
                                Info("   Revise o resumo abaixo antes de marcar");
                                Info("   'Assinar e Enviar' e executar de verdade.");
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                            }

                            int dryNormal = 0, dryAlterar = 0, dryExcluir = 0, dryErros = 0;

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

                            // ====== AGRUPAMENTO: perApur + Estab + Benef + DARF(normalizado) ======
                            var grupos = rows.GroupBy(r =>
                            {
                                var darf = ParseUtil.OnlyDigits(r.Grupo ?? "");
                                if (string.IsNullOrEmpty(darf)) darf = "SEM_DARF";
                                return new
                                {
                                    Per = ParseUtil.ToYearMonth(r.PerApur),
                                    Estab = ParseUtil.OnlyDigits(r.CnpjEstab),
                                    Benef = ParseUtil.OnlyDigits(r.CnpjBenef),
                                    Grupo = darf
                                };
                            });

                            // Controle de lote (50 eventos por lote)
                            int batchIndex = 0;
                            int currentBatchCount = 0;
                            var keysForBatch = new List<string>();
                            var pendingReceipts = new List<(string key, int rowNumber, string evtId)>();
                            var loteBuilder = new BatchBuilder();
                            bool hadRetifInBatch = false;

                            int idxGrupo = 0;

                            // === compatibilidade com chaves antigas (sem DARF) ===
                            string LegacyKey4020(Row4020 r)
                            {
                                var contrib = ParseUtil.OnlyDigits(r.CnpjContrib);
                                var per = ParseUtil.ToYearMonth(r.PerApur);
                                var estab = ParseUtil.OnlyDigits(r.CnpjEstab);
                                var benef = ParseUtil.OnlyDigits(r.CnpjBenef);
                                var dtfg = ParseUtil.ParseDate(ParseUtil.CleanInvisibles(r.DtFg)).ToString("yyyy-MM-dd");
                                var nat = ParseUtil.OnlyDigits(r.NatRend);
                                var bruto = ParseUtil.MoneyToBR(r.VlrRend, 2);
                                return $"R4020|{contrib}|{per}|{estab}|{benef}|{dtfg}|{nat}|{bruto}";
                            }

                            foreach (var grupo in grupos)
                            {
                                idxGrupo++;
                                try
                                {
                                    var linhas = grupo.ToList();
                                    Debug($"[Grupo {idxGrupo}] DARF={grupo.Key.Grupo} • per={grupo.Key.Per} • estab={grupo.Key.Estab} • benef={grupo.Key.Benef} • linhas={linhas.Count}");

                                    // ── Determina ação do grupo ────────────────────────────────────────
                                    bool isExclusao = linhas.Any(r => r.Acao == ExcelReader4020.ACAO_EXCLUIR);
                                    bool isRetif = !isExclusao && linhas.Any(r => r.Acao == ExcelReader4020.ACAO_ALTERAR);
                                    bool isRetifAction = isExclusao || isRetif;

                                    // ── Validações comuns (executam em Dry Run e envio real) ───────────
                                    var cnpjContrib0 = ParseUtil.OnlyDigits(linhas[0].CnpjContrib);
                                    if (string.IsNullOrWhiteSpace(cnpjContrib0) || !(cnpjContrib0.Length == 8 || cnpjContrib0.Length == 14))
                                        throw new Exception("CnpjContrib inválido (esperado 8 ou 14 dígitos).");

                                    var perApurYM0 = ParseUtil.ToYearMonth(linhas[0].PerApur);
                                    if (string.IsNullOrWhiteSpace(perApurYM0) || perApurYM0.Length != 7)
                                        throw new Exception("perApur inválido (esperado YYYY-MM).");

                                    if (r1000Map.Count > 0)
                                    {
                                        if (!r1000Map.TryGetValue(cnpjContrib0, out var iniValid0) || string.IsNullOrWhiteSpace(iniValid0))
                                            throw new Exception($"não há R-1000 vigente para {cnpjContrib0}.");
                                        if (string.CompareOrdinal(iniValid0, perApurYM0) > 0)
                                            throw new Exception($"R-1000 iniValid={iniValid0} > perApur={perApurYM0}.");
                                    }

                                    // ── Validação de nrRecibo para ALTERAR/EXCLUIR ─────────────────────
                                    if (isRetifAction)
                                    {
                                        var nrReciboCheck = linhas
                                            .Select(r => r.NrRecibo)
                                            .FirstOrDefault(s => !string.IsNullOrWhiteSpace(s));
                                        if (string.IsNullOrWhiteSpace(nrReciboCheck))
                                            nrReciboCheck = CurrentReceipts.GetRecibo(EventKeys.Key4020(linhas[0]));
                                        if (string.IsNullOrWhiteSpace(nrReciboCheck))
                                            throw new Exception(
                                                $"Ação={linhas.First(r => !string.IsNullOrWhiteSpace(r.Acao)).Acao} mas nrRecibo ausente. " +
                                                "Preencha a coluna NrRecibo com o recibo do envio original, " +
                                                "ou envie no modo normal primeiro para a tool salvar o recibo.");
                                    }
                                    else if (linhas.Any(r => r.Acao != ExcelReader4020.ACAO_ENVIAR &&
                                             r.Acao != ExcelReader4020.ACAO_ALTERAR &&
                                             r.Acao != ExcelReader4020.ACAO_EXCLUIR))
                                    {
                                        var bad = linhas.First(r => r.Acao != ExcelReader4020.ACAO_ENVIAR &&
                                                                     r.Acao != ExcelReader4020.ACAO_ALTERAR &&
                                                                     r.Acao != ExcelReader4020.ACAO_EXCLUIR);
                                        throw new Exception(
                                            $"Coluna Ação contém valor inesperado: '{bad.Acao}'. Use ENVIAR, ALTERAR ou EXCLUIR.");
                                    }

                                    // ── DRY RUN ────────────────────────────────────────────────────────
                                    if (isDryRun)
                                    {
                                        if (isExclusao)
                                        {
                                            Warn($"[DRY RUN] Grupo {idxGrupo}: EXCLUIR ⚠ | " +
                                                 $"per={perApurYM0} | estab={grupo.Key.Estab} | benef={grupo.Key.Benef} | linhas={linhas.Count}");
                                            dryExcluir++;
                                        }
                                        else if (isRetif)
                                        {
                                            Info($"[DRY RUN] Grupo {idxGrupo}: ALTERAR | " +
                                                 $"per={perApurYM0} | estab={grupo.Key.Estab} | benef={grupo.Key.Benef} | linhas={linhas.Count}");
                                            dryAlterar++;
                                        }
                                        else
                                        {
                                            var anyNew = linhas.Any(r =>
                                                !dedup.Contains(EventKeys.Key4020(r)) &&
                                                !dedup.Contains(LegacyKey4020(r)));
                                            if (!anyNew)
                                                Info($"[DRY RUN] Grupo {idxGrupo}: NORMAL (já enviado — seria ignorado) | per={perApurYM0}");
                                            else
                                                Info($"[DRY RUN] Grupo {idxGrupo}: NORMAL | " +
                                                     $"per={perApurYM0} | estab={grupo.Key.Estab} | benef={grupo.Key.Benef} | linhas={linhas.Count}");
                                            dryNormal++;
                                        }
                                        ok++;
                                        continue;
                                    }

                                    // ── ENVIO REAL ─────────────────────────────────────────────────────

                                    // Prepara certificado (uma única vez por execução)
                                    if (!File.Exists(txtPfx.Text)) { Error("Informe o .pfx para assinar."); ProgressError(); return; }
                                    if (string.IsNullOrEmpty(txtPwd.Text)) { Error("Informe a senha do .pfx."); ProgressError(); return; }
                                    _cert ??= ReinfXmlSigner.LoadPfx(txtPfx.Text, txtPwd.Text);

                                    byte tpAmb = (byte)(producao ? 1 : 2);

                                    // ── Filtra linhas válidas ──────────────────────────────────────────
                                    // ALTERAR/EXCLUIR: bypass de dedup
                                    // NORMAL: aplica dedup por linha
                                    var linhasValidas = new List<Row4020>();
                                    foreach (var r in linhas)
                                    {
                                        if (!isRetifAction)
                                        {
                                            var key = EventKeys.Key4020(r);
                                            var legacy = LegacyKey4020(r);
                                            if (seenThisRun.Contains(key) || seenThisRun.Contains(legacy))
                                            {
                                                Warn($"[Grupo {idxGrupo}] L{r.RowNumber}: duplicado na mesma planilha. Ignorado.");
                                                continue;
                                            }
                                            if (dedup.Contains(key) || dedup.Contains(legacy))
                                            {
                                                Warn($"[Grupo {idxGrupo}] L{r.RowNumber}: já enviada anteriormente. Ignorada.");
                                                continue;
                                            }
                                            seenThisRun.Add(key);
                                            seenThisRun.Add(legacy);
                                        }
                                        linhasValidas.Add(r);
                                    }

                                    if (linhasValidas.Count == 0)
                                    {
                                        Info($"[Grupo {idxGrupo}] Nenhuma linha elegível (todas duplicadas ou já enviadas).");
                                        continue;
                                    }

                                    // ── Gera XML conforme a ação do grupo ─────────────────────────────
                                    string unsignedXml;
                                    string evtId;
                                    string baseName;
                                    bool isExclusaoEvt = false;

                                    if (isExclusao)
                                    {
                                        // R-9000 para R-4020
                                        Info($"📦 [R-9000←R-4020] Gerando XML de exclusão para Beneficiário: {grupo.Key.Benef} | Ação: EXCLUIR | Itens: {linhasValidas.Count}");
                                        var rowExcl = linhasValidas.FirstOrDefault(r => r.Acao == ExcelReader4020.ACAO_EXCLUIR)
                                                      ?? linhasValidas[0];
                                        var nrRecibo = string.IsNullOrWhiteSpace(rowExcl.NrRecibo)
                                            ? CurrentReceipts.GetRecibo(EventKeys.Key4020(rowExcl))!
                                            : rowExcl.NrRecibo;

                                        var (xml9000, id9000) = XmlBuilder4020.BuildR9000(
                                            cnpjContrib0, nrRecibo, perApurYM0, tpAmb);
                                        unsignedXml = xml9000;
                                        evtId = id9000;
                                        baseName = $"R9000_EXCLUIR_R4020_{cnpjContrib0}_{perApurYM0}_{grupo.Key.Estab}_{idxGrupo}.xml";
                                        isExclusaoEvt = true;
                                        hadRetifInBatch = true;
                                    }
                                    else if (isRetif)
                                    {
                                        // Retificação: indRetif=2
                                        Info($"📦 [R-4020] Gerando XML para Beneficiário: {grupo.Key.Benef} | Ação: ALTERAR | Itens: {linhasValidas.Count}");
                                        var nrRecibo = linhasValidas
                                            .Select(r => r.NrRecibo)
                                            .FirstOrDefault(s => !string.IsNullOrWhiteSpace(s))
                                            ?? CurrentReceipts.GetRecibo(EventKeys.Key4020(linhasValidas[0]))
                                            ?? throw new Exception("nrRecibo ausente para retificação ALTERAR.");

                                        var built2 = XmlBuilder4020.BuildGrouped(linhasValidas, tpAmb, indRetif: 2, nrRecibo: nrRecibo);
                                        unsignedXml = built2.Reinf;
                                        evtId = built2.Id;
                                        baseName = $"R4020_ALTERAR_{built2.NrInsc}_{built2.PerApur}_{grupo.Key.Estab}_{idxGrupo}.xml";
                                        hadRetifInBatch = true;
                                    }
                                    else
                                    {
                                        // Inclusão original (ENVIAR)
                                        Info($"📦 [R-4020] Gerando XML para Beneficiário: {grupo.Key.Benef} | Ação: ENVIAR | Itens: {linhasValidas.Count}");
                                        var built2 = XmlBuilder4020.BuildGrouped(linhasValidas, tpAmb);
                                        unsignedXml = built2.Reinf;
                                        evtId = built2.Id;
                                        baseName = $"R4020_{built2.NrInsc}_{built2.PerApur}_{grupo.Key.Estab}_{grupo.Key.Benef}_{grupo.Key.Grupo}_{idxGrupo}.xml";
                                    }

                                    var outPath = Path.Combine(runDir, baseName);
                                    if (_saveUnsignedXml)
                                        File.WriteAllText(outPath, unsignedXml, new UTF8Encoding(false));
                                    else
                                        Info($"Gerado: {baseName} (não salvo — preferências)");

                                    Info($"Certificado: e-CNPJ • Thumb {ShortThumb(_cert.Thumbprint)}");
                                    var finalXml = isExclusaoEvt
                                        ? ReinfXmlSigner.SignR9000(unsignedXml, _cert)
                                        : ReinfXmlSigner.SignAtRoot(unsignedXml, _cert);

                                    var okLocal = ReinfXmlSigner.VerifyLocal(finalXml, out var algos);
                                    Debug($"Verificação local = {okLocal}; C14N={algos.canon}");

                                    if (_saveSignedXml)
                                    {
                                        var sp = Path.Combine(runDir, Path.GetFileNameWithoutExtension(outPath) + ".assinado.xml");
                                        File.WriteAllText(sp, finalXml, new UTF8Encoding(false));
                                        Success($"ASSINADO: {Path.GetFileName(sp)}");
                                    }
                                    else
                                    {
                                        Info("XML assinado (não salvo — preferências).");
                                    }

                                    // ── Adiciona ao lote ───────────────────────────────────────────────
                                    // cnpjContrib para o lote: usa o do grupo (já validado acima)
                                    loteBuilder.AddEvent(evtId, finalXml, 1, cnpjContrib0);
                                    keysForBatch.AddRange(linhasValidas.Select(EventKeys.Key4020));

                                    // pendingReceipts: uma entrada por linha (exclusão não gera recibo novo)
                                    if (!isExclusaoEvt)
                                    {
                                        foreach (var r in linhasValidas)
                                            pendingReceipts.Add((EventKeys.Key4020(r), r.RowNumber, evtId));
                                    }

                                    currentBatchCount++;
                                    ok++;

                                    if (currentBatchCount >= MAX_EVENTS_PER_BATCH)
                                    {
                                        batchIndex++;
                                        await FlushBatchAsync(loteBuilder, keysForBatch, runDir, producao, batchIndex,
                                                              pendingReceipts, isRetificacao: hadRetifInBatch, eventType: "R4020");
                                        loteBuilder = new BatchBuilder();
                                        keysForBatch = new List<string>();
                                        pendingReceipts = new List<(string, int, string)>();
                                        currentBatchCount = 0;
                                        hadRetifInBatch = false;
                                    }
                                }
                                catch (Exception exGr)
                                {
                                    fail++;
                                    if (isDryRun) dryErros++;
                                    Error($"[Grupo {idxGrupo}] falhou: {exGr.Message}");
                                    Debug(exGr.ToString());
                                }
                            }

                            // Flush do último lote (apenas no envio real)
                            if (!isDryRun && currentBatchCount > 0)
                            {
                                batchIndex++;
                                await FlushBatchAsync(loteBuilder, keysForBatch, runDir, producao, batchIndex,
                                                      pendingReceipts, isRetificacao: hadRetifInBatch, eventType: "R4020");
                            }

                            // ── Resumo ─────────────────────────────────────────────────────────────
                            if (isDryRun)
                            {
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                                Info($"🔍 DRY RUN concluído:");
                                Info($"   • Inclusões normais : {dryNormal}");
                                Info($"   • ALTERAR           : {dryAlterar}");
                                Info($"   • EXCLUIR ⚠         : {dryExcluir}");
                                if (dryErros > 0)
                                    Error($"   • Erros que impediriam envio: {dryErros}  ← CORRIJA ANTES DE ENVIAR");
                                else
                                    Success("   • Nenhum erro encontrado. Pronto para envio real.");
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                            }
                            else
                            {
                                Success($"R-4020 finalizado. Lotes: {Math.Max(batchIndex, 0)} • Sucesso={ok} • Falhas={fail}");
                            }

                            break;
                        }




                    // ========================= R2010 =========================
                    case "R2010":
                        {
                            const int MAX_EVENTS_PER_BATCH = 50;

                            Warn("Antes do R-2010, garanta que há um R-1000 vigente para o CNPJ (iniValid ≤ perApur).");

                            var rows = ExcelReader2010.Load(txtExcel.Text, "R2010", this).ToList();
                            Success($"Planilha lida. Linhas válidas: {rows.Count}");

                            // ── Sumário de pré-processamento ───────────────────────────────────────
                            {
                                int cntEnviar  = rows.Count(rr => rr.Acao == ExcelReader2010.ACAO_ENVIAR);
                                int cntAlterar = rows.Count(rr => rr.Acao == ExcelReader2010.ACAO_ALTERAR);
                                int cntExcluir = rows.Count(rr => rr.Acao == ExcelReader2010.ACAO_EXCLUIR);
                                Info($"🔍 Checkout do Lote: {cntEnviar} Novos Envios, {cntAlterar} Alterações, " +
                                     $"{cntExcluir} Exclusões detectadas. Iniciando transmissão...");

                                // Detecta ações mistas ENVIAR + ALTERAR para o mesmo Prestador
                                var gruposPorPrest = rows.GroupBy(rr => new
                                {
                                    Per   = ParseUtil.ToYearMonth(rr.PerApur),
                                    Estab = ParseUtil.OnlyDigits(rr.CnpjEstabTom),
                                    Prest = ParseUtil.OnlyDigits(rr.CnpjPrestador)
                                });
                                bool temMisto = false;
                                foreach (var gb in gruposPorPrest)
                                {
                                    var acoes = gb.Select(rr => rr.Acao).Distinct().ToList();
                                    if (acoes.Contains(ExcelReader2010.ACAO_ENVIAR) &&
                                        (acoes.Contains(ExcelReader2010.ACAO_ALTERAR) ||
                                         acoes.Contains(ExcelReader2010.ACAO_EXCLUIR)))
                                    {
                                        Error($"Inconsistência detectada: Prestador {gb.Key.Prest} " +
                                              $"(per={gb.Key.Per} estab={gb.Key.Estab}) tem linhas mistas de " +
                                              $"ENVIAR e ALTERAR/EXCLUIR. Corrija a planilha antes de prosseguir.");
                                        temMisto = true;
                                    }
                                }
                                if (temMisto)
                                    throw new Exception("Abortado: Existem grupos com ações mistas (ENVIAR + ALTERAR/EXCLUIR). " +
                                                        "Revise os logs acima e corrija a planilha.");
                            }

                            // ── Modo ────────────────────────────────────────────────────────────
                            bool isDryRun = !chkAssinarEnviar.Checked;
                            if (isDryRun)
                            {
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                                Info("🔍 DRY RUN — nenhum dado será enviado.");
                                Info("   Revise o resumo abaixo antes de marcar");
                                Info("   'Assinar e Enviar' e executar de verdade.");
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                            }

                            int dryNormal = 0, dryAlterar = 0, dryExcluir = 0, dryErros = 0;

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

                            // ====== AGRUPAMENTO: perApur + EstabTom + Prestador + indObra ======
                            var grupos = rows.GroupBy(r => new
                            {
                                Per = ParseUtil.ToYearMonth(r.PerApur),
                                Estab = ParseUtil.OnlyDigits(r.CnpjEstabTom),
                                Prest = ParseUtil.OnlyDigits(r.CnpjPrestador),
                                Obra = (r.IndObra ?? "0").Trim() == "1" ? "1" : "0"
                            });

                            // Controle de lote (50 eventos por lote)
                            int batchIndex = 0;
                            int currentBatchCount = 0;
                            var keysForBatch = new List<string>();
                            var pendingReceipts = new List<(string key, int rowNumber, string evtId)>();
                            var loteBuilder = new BatchBuilder();
                            bool hadRetifInBatch = false;

                            int idxGrupo = 0;
                            foreach (var grupo in grupos)
                            {
                                idxGrupo++;
                                try
                                {
                                    var linhas = grupo.ToList();
                                    Debug($"[Grupo {idxGrupo}] per={grupo.Key.Per} • estab={grupo.Key.Estab} • prest={grupo.Key.Prest} • obra={grupo.Key.Obra} • linhas={linhas.Count}");

                                    // ── Determina ação do grupo ────────────────────────────────────────
                                    bool isExclusao = linhas.Any(r => r.Acao == ExcelReader2010.ACAO_EXCLUIR);
                                    bool isRetif = !isExclusao && linhas.Any(r => r.Acao == ExcelReader2010.ACAO_ALTERAR);
                                    bool isRetifAction = isExclusao || isRetif;

                                    // ── Validações comuns ──────────────────────────────────────────────
                                    var cnpjContrib0 = ParseUtil.OnlyDigits(linhas[0].CnpjContrib);
                                    if (string.IsNullOrWhiteSpace(cnpjContrib0) || !(cnpjContrib0.Length == 8 || cnpjContrib0.Length == 14))
                                        throw new Exception("CnpjContrib inválido (esperado 8 ou 14 dígitos).");

                                    var perApurYM0 = ParseUtil.ToYearMonth(linhas[0].PerApur);
                                    if (string.IsNullOrWhiteSpace(perApurYM0) || perApurYM0.Length != 7)
                                        throw new Exception("perApur inválido (esperado YYYY-MM).");

                                    if (r1000Map.Count > 0)
                                    {
                                        if (!r1000Map.TryGetValue(cnpjContrib0, out var iniValid0) || string.IsNullOrWhiteSpace(iniValid0))
                                            throw new Exception($"não há R-1000 vigente para {cnpjContrib0}.");
                                        if (string.CompareOrdinal(iniValid0, perApurYM0) > 0)
                                            throw new Exception($"R-1000 iniValid={iniValid0} > perApur={perApurYM0}.");
                                    }

                                    // ── Validação de nrRecibo para ALTERAR/EXCLUIR ─────────────────────
                                    if (isRetifAction)
                                    {
                                        var nrReciboCheck = linhas
                                            .Select(r => r.NrRecibo)
                                            .FirstOrDefault(s => !string.IsNullOrWhiteSpace(s));
                                        if (string.IsNullOrWhiteSpace(nrReciboCheck))
                                            nrReciboCheck = CurrentReceipts.GetRecibo(EventKeys.Key2010(linhas[0]));
                                        if (string.IsNullOrWhiteSpace(nrReciboCheck))
                                            throw new Exception(
                                                $"Ação={linhas.First(r => !string.IsNullOrWhiteSpace(r.Acao)).Acao} mas nrRecibo ausente. " +
                                                "Preencha a coluna NrRecibo (L) com o recibo do envio original, " +
                                                "ou envie no modo normal primeiro para a tool salvar o recibo.");
                                    }
                                    else if (linhas.Any(r => r.Acao != ExcelReader2010.ACAO_ENVIAR &&
                                             r.Acao != ExcelReader2010.ACAO_ALTERAR &&
                                             r.Acao != ExcelReader2010.ACAO_EXCLUIR))
                                    {
                                        var bad = linhas.First(r => r.Acao != ExcelReader2010.ACAO_ENVIAR &&
                                                                     r.Acao != ExcelReader2010.ACAO_ALTERAR &&
                                                                     r.Acao != ExcelReader2010.ACAO_EXCLUIR);
                                        throw new Exception(
                                            $"Coluna Ação contém valor inesperado: '{bad.Acao}'. Use ENVIAR, ALTERAR ou EXCLUIR.");
                                    }

                                    // ── DRY RUN ────────────────────────────────────────────────────────
                                    if (isDryRun)
                                    {
                                        if (isExclusao)
                                        {
                                            Warn($"[DRY RUN] Grupo {idxGrupo}: EXCLUIR ⚠ | " +
                                                 $"per={perApurYM0} | estab={grupo.Key.Estab} | prest={grupo.Key.Prest} | linhas={linhas.Count}");
                                            dryExcluir++;
                                        }
                                        else if (isRetif)
                                        {
                                            Info($"[DRY RUN] Grupo {idxGrupo}: ALTERAR | " +
                                                 $"per={perApurYM0} | estab={grupo.Key.Estab} | prest={grupo.Key.Prest} | linhas={linhas.Count}");
                                            dryAlterar++;
                                        }
                                        else
                                        {
                                            var anyNew = linhas.Any(r => !dedup.Contains(EventKeys.Key2010(r)));
                                            if (!anyNew)
                                                Info($"[DRY RUN] Grupo {idxGrupo}: NORMAL (já enviado — seria ignorado) | per={perApurYM0}");
                                            else
                                                Info($"[DRY RUN] Grupo {idxGrupo}: NORMAL | " +
                                                     $"per={perApurYM0} | estab={grupo.Key.Estab} | prest={grupo.Key.Prest} | linhas={linhas.Count}");
                                            dryNormal++;
                                        }
                                        ok++;
                                        continue;
                                    }

                                    // ── ENVIO REAL ─────────────────────────────────────────────────────

                                    if (!File.Exists(txtPfx.Text)) { Error("Informe o .pfx para assinar."); ProgressError(); return; }
                                    if (string.IsNullOrEmpty(txtPwd.Text)) { Error("Informe a senha do .pfx."); ProgressError(); return; }
                                    _cert ??= ReinfXmlSigner.LoadPfx(txtPfx.Text, txtPwd.Text);

                                    byte tpAmb = (byte)(producao ? 1 : 2);

                                    // ── Filtra linhas válidas ──────────────────────────────────────────
                                    var linhasValidas = new List<Row2010>();
                                    foreach (var r in linhas)
                                    {
                                        if (!isRetifAction)
                                        {
                                            var key = EventKeys.Key2010(r);
                                            if (seenThisRun.Contains(key))
                                            {
                                                Warn($"[Grupo {idxGrupo}] L{r.RowNumber}: duplicado na mesma planilha. Ignorado.");
                                                continue;
                                            }
                                            if (dedup.Contains(key))
                                            {
                                                Warn($"[Grupo {idxGrupo}] L{r.RowNumber}: já enviada anteriormente. Ignorada.");
                                                continue;
                                            }
                                            seenThisRun.Add(key);
                                        }
                                        linhasValidas.Add(r);
                                    }

                                    if (linhasValidas.Count == 0)
                                    {
                                        Info($"[Grupo {idxGrupo}] Nenhuma linha elegível (todas duplicadas ou já enviadas).");
                                        continue;
                                    }

                                    // ── Gera XML conforme a ação do grupo ─────────────────────────────
                                    string unsignedXml;
                                    string evtId;
                                    string baseName;
                                    bool isExclusaoEvt = false;

                                    if (isExclusao)
                                    {
                                        Info($"📦 [R-9000←R-2010] Gerando XML de exclusão para Prestador: {grupo.Key.Prest} | Ação: EXCLUIR | Itens: {linhasValidas.Count}");
                                        var rowExcl = linhasValidas.FirstOrDefault(r => r.Acao == ExcelReader2010.ACAO_EXCLUIR)
                                                      ?? linhasValidas[0];
                                        var nrRecibo = string.IsNullOrWhiteSpace(rowExcl.NrRecibo)
                                            ? CurrentReceipts.GetRecibo(EventKeys.Key2010(rowExcl))!
                                            : rowExcl.NrRecibo;

                                        var (xml9000, id9000) = XmlBuilder2010.BuildR9000(
                                            cnpjContrib0, nrRecibo, perApurYM0, tpAmb);
                                        unsignedXml = xml9000;
                                        evtId = id9000;
                                        baseName = $"R9000_EXCLUIR_R2010_{cnpjContrib0}_{perApurYM0}_{grupo.Key.Estab}_{idxGrupo}.xml";
                                        isExclusaoEvt = true;
                                        hadRetifInBatch = true;
                                    }
                                    else if (isRetif)
                                    {
                                        Info($"📦 [R-2010] Gerando XML para Prestador: {grupo.Key.Prest} | Ação: ALTERAR | Itens: {linhasValidas.Count}");
                                        var nrRecibo = linhasValidas
                                            .Select(r => r.NrRecibo)
                                            .FirstOrDefault(s => !string.IsNullOrWhiteSpace(s))
                                            ?? CurrentReceipts.GetRecibo(EventKeys.Key2010(linhasValidas[0]))
                                            ?? throw new Exception("nrRecibo ausente para retificação ALTERAR.");

                                        var built2 = XmlBuilder2010.BuildGrouped(linhasValidas, tpAmb, indRetif: 2, nrRecibo: nrRecibo);
                                        unsignedXml = built2.Reinf;
                                        evtId = built2.Id;
                                        baseName = $"R2010_ALTERAR_{built2.NrInsc}_{built2.PerApur}_{grupo.Key.Estab}_{idxGrupo}.xml";
                                        hadRetifInBatch = true;
                                    }
                                    else
                                    {
                                        // Inclusão original (ENVIAR)
                                        Info($"📦 [R-2010] Gerando XML para Prestador: {grupo.Key.Prest} | Ação: ENVIAR | Itens: {linhasValidas.Count}");
                                        var built2 = XmlBuilder2010.BuildGrouped(linhasValidas, tpAmb);
                                        unsignedXml = built2.Reinf;
                                        evtId = built2.Id;
                                        baseName = $"R2010_{built2.NrInsc}_{built2.PerApur}_{grupo.Key.Estab}_{grupo.Key.Prest}_{idxGrupo}.xml";
                                    }

                                    var outPath = Path.Combine(runDir, baseName);
                                    if (_saveUnsignedXml)
                                        File.WriteAllText(outPath, unsignedXml, new UTF8Encoding(false));
                                    else
                                        Info($"Gerado: {baseName} (não salvo — preferências)");

                                    Info($"Certificado: e-CNPJ • Thumb {ShortThumb(_cert.Thumbprint)}");
                                    var finalXml = isExclusaoEvt
                                        ? ReinfXmlSigner.SignR9000(unsignedXml, _cert)
                                        : ReinfXmlSigner.SignAtRoot(unsignedXml, _cert);

                                    var okLocal = ReinfXmlSigner.VerifyLocal(finalXml, out var algos);
                                    Debug($"Verificação local = {okLocal}; C14N={algos.canon}");

                                    if (_saveSignedXml)
                                    {
                                        var sp = Path.Combine(runDir, Path.GetFileNameWithoutExtension(outPath) + ".assinado.xml");
                                        File.WriteAllText(sp, finalXml, new UTF8Encoding(false));
                                        Success($"ASSINADO: {Path.GetFileName(sp)}");
                                    }
                                    else
                                    {
                                        Info("XML assinado (não salvo — preferências).");
                                    }

                                    loteBuilder.AddEvent(evtId, finalXml, 1, cnpjContrib0);
                                    keysForBatch.AddRange(linhasValidas.Select(EventKeys.Key2010));

                                    if (!isExclusaoEvt)
                                    {
                                        foreach (var r in linhasValidas)
                                            pendingReceipts.Add((EventKeys.Key2010(r), r.RowNumber, evtId));
                                    }

                                    currentBatchCount++;
                                    ok++;

                                    if (currentBatchCount >= MAX_EVENTS_PER_BATCH)
                                    {
                                        batchIndex++;
                                        await FlushBatchAsync(loteBuilder, keysForBatch, runDir, producao, batchIndex,
                                                              pendingReceipts, isRetificacao: hadRetifInBatch, eventType: "R2010");
                                        loteBuilder = new BatchBuilder();
                                        keysForBatch = new List<string>();
                                        pendingReceipts = new List<(string, int, string)>();
                                        currentBatchCount = 0;
                                        hadRetifInBatch = false;
                                    }
                                }
                                catch (Exception exGr)
                                {
                                    fail++;
                                    if (isDryRun) dryErros++;
                                    Error($"[Grupo {idxGrupo}] falhou: {exGr.Message}");
                                    Debug(exGr.ToString());
                                }
                            }

                            // Flush do último lote (apenas no envio real)
                            if (!isDryRun && currentBatchCount > 0)
                            {
                                batchIndex++;
                                await FlushBatchAsync(loteBuilder, keysForBatch, runDir, producao, batchIndex,
                                                      pendingReceipts, isRetificacao: hadRetifInBatch, eventType: "R2010");
                            }

                            // ── Resumo ─────────────────────────────────────────────────────────────
                            if (isDryRun)
                            {
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                                Info($"🔍 DRY RUN concluído:");
                                Info($"   • Inclusões normais : {dryNormal}");
                                Info($"   • ALTERAR           : {dryAlterar}");
                                Info($"   • EXCLUIR ⚠         : {dryExcluir}");
                                if (dryErros > 0)
                                    Error($"   • Erros que impediriam envio: {dryErros}  ← CORRIJA ANTES DE ENVIAR");
                                else
                                    Success("   • Nenhum erro encontrado. Pronto para envio real.");
                                Info("━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━━");
                            }
                            else
                            {
                                Success($"R-2010 finalizado. Lotes: {Math.Max(batchIndex, 0)} • Sucesso={ok} • Falhas={fail}");
                            }

                            break;
                        }



                    // ========================= R1000 =========================
                    case "R1000":
                        {
                            const int MAX_EVENTS_PER_BATCH = 50;

                            var rows = ExcelReaderR1000.Load(txtExcel.Text, "R1000", this).ToList();
                            Success($"Planilha lida. Linhas válidas: {rows.Count}");

                            int idx = 0, batchIndex = 0, currentBatchCount = 0;
                            var keysForBatch = new List<string>();
                            var loteBuilder = new BatchBuilder();

                            foreach (var r in rows)
                            {
                                idx++;
                                try
                                {
                                    var key = EventKeys.KeyR1000(r);

                                    if (seenThisRun.Contains(key))
                                    {
                                        Warn($"Linha {idx}: R-1000 duplicado (mesmo CNPJ+iniValid). Ignorado.");
                                        continue;
                                    }
                                    if (dedup.Contains(key))
                                    {
                                        Warn($"Linha {idx}: R-1000 já enviado anteriormente. Ignorado.");
                                        continue;
                                    }
                                    seenThisRun.Add(key);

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

                                    if (_saveUnsignedXml)
                                        File.WriteAllText(path, unsignedXml, new UTF8Encoding(false));
                                    else
                                        Info($"Gerado: {baseName} (não salvo — preferências)");

                                    if (chkAssinarEnviar.Checked)
                                    {
                                        if (!File.Exists(txtPfx.Text))
                                        {
                                            Error("Informe o .pfx para assinar.");
                                            ProgressError();
                                            return;
                                        }
                                        if (string.IsNullOrEmpty(txtPwd.Text))
                                        {
                                            Error("Informe a senha do .pfx.");
                                            ProgressError();
                                            return;
                                        }
                                        _cert ??= ReinfXmlSigner.LoadPfx(txtPfx.Text, txtPwd.Text);
                                        Info($"Certificado: e-CNPJ • Thumb {ShortThumb(_cert.Thumbprint)}");

                                        var finalXml = ReinfXmlSigner.SignR1000(unsignedXml, _cert);

                                        var okLocal = ReinfXmlSigner.VerifyLocal(finalXml, out var algos);
                                        Debug($"Verificação local R1000 = {okLocal}; C14N={algos.canon}; Transforms=[{string.Join(", ", algos.transforms ?? Array.Empty<string>())}]");

                                        if (ReinfXmlSigner.TryRecomputeDigestForDebug(finalXml, out var esperado, out var calc))
                                            Debug($"Digest R1000 confere? {string.Equals(esperado, calc, StringComparison.Ordinal)} | esperado={esperado} | calc={calc}");

                                        var hasSigInsideEvt = ContainsSignatureInsideEvent(finalXml);
                                        Debug($"Signature dentro do evento (R1000)? {hasSigInsideEvt}");

                                        if (_saveSignedXml)
                                        {
                                            var signedPath = Path.Combine(runDir, Path.GetFileNameWithoutExtension(path) + ".assinado.xml");
                                            File.WriteAllText(signedPath, finalXml, new UTF8Encoding(false));
                                            Success($"ASSINADO: {Path.GetFileName(signedPath)}");
                                        }
                                        else
                                        {
                                            Info("XML assinado (não salvo — preferências).");
                                        }

                                        loteBuilder.AddEvent(built.Id, finalXml, built.TpInsc, built.NrInsc);
                                        keysForBatch.Add(key);
                                        currentBatchCount++;
                                        ok++;

                                        if (currentBatchCount >= MAX_EVENTS_PER_BATCH)
                                        {
                                            batchIndex++;
                                            await FlushBatchAsync(loteBuilder, keysForBatch, runDir, producao, batchIndex);
                                            loteBuilder = new BatchBuilder();
                                            keysForBatch = new List<string>();
                                            currentBatchCount = 0;
                                        }
                                    }
                                    else
                                    {
                                        ok++;
                                        Success($"[OK] {baseName}");
                                    }
                                }
                                catch (Exception ex)
                                {
                                    fail++;
                                    Error($"Linha {idx} falhou: {ex.Message}");
                                    Debug(ex.ToString());
                                }
                            }

                            if (chkAssinarEnviar.Checked && currentBatchCount > 0)
                            {
                                batchIndex++;
                                await FlushBatchAsync(loteBuilder, keysForBatch, runDir, producao, batchIndex);
                            }

                            Success($"R-1000 finalizado. Lotes criados: {Math.Max(batchIndex, 0)} • Sucesso={ok} • Falhas={fail}");
                            break;
                        }

                    default:
                        Error($"Tipo de evento/aba não suportado: {eventType}. Use R4010, R4020, R2010 ou R1000.");
                        ProgressError();
                        return;
                }

                // Ao chegar aqui, todos os lotes do case já foram enviados/consultados/commitados.
                ProgressSuccess();
            }
            catch (Exception ex)
            {
                Error("Falha: " + ex.Message);
                Debug(ex.ToString());
                ProgressError();
                OpenOutFolderIfExists();
            }
            finally
            {
                btnGerar.Enabled = btnExcel.Enabled = btnOut.Enabled = btnPfx.Enabled = true;
            }
        }




       

        // ======= Consulta manual (protocolo em memória) =======
        private void StartPolling()
        {
            if (_autoPolling) return;
            if (string.IsNullOrWhiteSpace(_lastProtocolo))
            {
                Warn("Sem protocolo para consultar automaticamente.");
                return;
            }
            _autoPolling = true;
            _pollTimer.Start();
        }

        private void StopPolling(string? msg = null)
        {
            _pollTimer.Stop();
            _autoPolling = false;
            _pollBusy = false;
            if (!string.IsNullOrWhiteSpace(msg)) Info(msg);
        }

        private async void PollTimer_Tick(object? sender, EventArgs e)
        {
            if (_pollBusy) return;
            _pollBusy = true;

            try
            {
                if (string.IsNullOrWhiteSpace(_lastProtocolo))
                {
                    StopPolling("Consulta automática encerrada (sem protocolo).");
                    return;
                }
                if (_cert == null)
                {
                    StopPolling("Consulta automática encerrada (certificado não carregado).");
                    return;
                }

                var xml = await ReinfRestClient.ConsultarAsync(_lastProtocolo!, _cert!, _producao, log: null);
                var ehFinal = IsFinalLoteStatus(xml, out var desc);

                if (ehFinal)
                {
                    var outDir = _lastRunOutDir ?? (Directory.Exists(txtOut.Text) ? txtOut.Text : AppContext.BaseDirectory);
                    var path = Path.Combine(outDir, $"retorno_{_lastProtocolo}_final.xml");
                    File.WriteAllText(path, xml, Encoding.UTF8);
                    Success($"Consulta final salva: {ShortPath(path)}");
                    Info(ResumoConsulta(xml));

                    // commit e abrir pasta (se estivéssemos usando _pendingKeysToCommit)
                    CurrentDedup.AddMany(_pendingKeysToCommit);
                    _pendingKeysToCommit.Clear();


                    CommitReceipts(xml, _pendingReceiptsToCommit, isRetificacao: false, eventType: _pendingEventType);
                    _pendingReceiptsToCommit.Clear();



                    OpenOutFolderIfExists();
                    ProgressSuccess();

                    StopPolling("Processamento concluído.");
                }
                // else: ainda processando — timer continua, sem logar nada
            }
            catch (Exception ex)
            {
                Error("Falha na consulta automática: " + ex.Message);
                Debug(ex.ToString());
                ProgressError();
                StopPolling("Consulta automática encerrada por erro.");
            }
            finally
            {
                _pollBusy = false;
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
                if (_autoPolling)
                {
                    Info("Consulta automática ativa. Aguarde concluir…");
                    return;
                }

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

                var ehFinal = IsFinalLoteStatus(xml, out var desc);
                if (ehFinal)
                {
                    var outDir = _lastRunOutDir ?? (Directory.Exists(txtOut.Text) ? txtOut.Text : AppContext.BaseDirectory);
                    var path = Path.Combine(outDir, $"retorno_{_lastProtocolo}_final.xml");
                    File.WriteAllText(path, xml, Encoding.UTF8);
                    Success($"Consulta final salva: {ShortPath(path)}");
                }
                else
                {
                    Info($"Ainda em processamento ({desc}). Nada salvo.");
                }

                Info(ResumoConsulta(xml));
            }
            catch (Exception ex)
            {
                Error("Falha na consulta: " + ex.Message);
                Debug(ex.ToString());
            }
        }

        private static bool IsFinalLoteStatus(string retornoXml, out string? statusDesc)
        {
            statusDesc = null;
            try
            {
                var doc = new XmlDocument { PreserveWhitespace = true };
                doc.LoadXml(retornoXml);

                var cd = doc.SelectSingleNode("//*[local-name()='cdResposta']")?.InnerText?.Trim();
                statusDesc = doc.SelectSingleNode("//*[local-name()='descResposta']")?.InnerText?.Trim();
                // cdResposta == "1" => aguardando => NÃO final
                return !string.Equals(cd, "1", StringComparison.OrdinalIgnoreCase);
            }
            catch
            {
                return false;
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
                Debug(ex.ToString());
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
            var sb = new System.Text.StringBuilder();
            sb.AppendLine("========================================");
            sb.AppendLine("  ASSINADOR EFD-REINF - GUIA DE USO");
            sb.AppendLine("========================================");
            sb.AppendLine();
            sb.AppendLine("O QUE ESTE APLICATIVO FAZ");
            sb.AppendLine("---------------------------");
            sb.AppendLine("Le a planilha modelo, monta os eventos XML da EFD-REINF,");
            sb.AppendLine("assina com o certificado digital (e-CNPJ A1) e envia para");
            sb.AppendLine("a Receita Federal. Apos cada envio aceito, o numero do");
            sb.AppendLine("recibo e gravado automaticamente na planilha (col NrRecibo).");
            sb.AppendLine();
            sb.AppendLine("PRE-REQUISITOS");
            sb.AppendLine("---------------");
            sb.AppendLine("- Planilha modelo preenchida (.xlsx ou .xlsm).");
            sb.AppendLine("- Certificado digital e-CNPJ A1 (.pfx ou .p12).");
            sb.AppendLine("- Senha do certificado.");
            sb.AppendLine("- IMPORTANTE: o R-1000 do CNPJ deve ser enviado antes");
            sb.AppendLine("  de qualquer outro evento. Ele cadastra o contribuinte");
            sb.AppendLine("  no sistema da Receita Federal.");
            sb.AppendLine();
            sb.AppendLine("PASSO A PASSO");
            sb.AppendLine("--------------");
            sb.AppendLine("1. [Planilha...] - selecione o arquivo Excel da empresa.");
            sb.AppendLine("2. [Saida...]    - escolha a pasta onde os retornos serao");
            sb.AppendLine("                   salvos.");
            sb.AppendLine("3. Ambiente:");
            sb.AppendLine("   - Homologacao: ambiente de testes, sem efeito fiscal.");
            sb.AppendLine("   - Producao:    envio real para a Receita Federal.");
            sb.AppendLine("4. Evento: escolha o evento correspondente a aba da planilha");
            sb.AppendLine("   que voce preencheu (R-1000, R-4010, R-4020 ou R-2010).");
            sb.AppendLine("5. [Certificado...] - selecione o arquivo .pfx do e-CNPJ.");
            sb.AppendLine("6. Senha: informe a senha do certificado.");
            sb.AppendLine("7. RECOMENDADO: na primeira vez, deixe 'Assinar e Enviar'");
            sb.AppendLine("   DESMARCADO. A tool simulara o envio e mostrara o resumo");
            sb.AppendLine("   no LOG sem enviar nada. Revise antes de confirmar.");
            sb.AppendLine("8. Clique em [Gerar Assinatura].");
            sb.AppendLine("9. Se o LOG estiver OK, marque 'Assinar e Enviar' e clique");
            sb.AppendLine("   em [Gerar Assinatura] novamente para enviar de verdade.");
            sb.AppendLine();
            sb.AppendLine("EVENTOS DISPONIVEIS");
            sb.AppendLine("--------------------");
            sb.AppendLine("R-1000  Cadastro do contribuinte. Envie uma vez por CNPJ");
            sb.AppendLine("        antes de qualquer outro evento.");
            sb.AppendLine();
            sb.AppendLine("R-4010  Pagamentos a Pessoas Fisicas (pro-labore, autonomos,");
            sb.AppendLine("        alugueis PF etc.). Uma linha da planilha = um evento.");
            sb.AppendLine();
            sb.AppendLine("R-4020  Pagamentos a Pessoas Juridicas (honorarios PJ,");
            sb.AppendLine("        servicos de empresa etc.). Linhas do mesmo CNPJ");
            sb.AppendLine("        beneficiario no mesmo periodo sao agrupadas em um");
            sb.AppendLine("        unico evento automaticamente.");
            sb.AppendLine();
            sb.AppendLine("R-2010  Servicos tomados com retencao de INSS/CPRB.");
            sb.AppendLine("        A aliquota (11% ou 3,5%) e calculada automaticamente");
            sb.AppendLine("        com base na coluna 'Contrib. CPRB' da planilha.");
            sb.AppendLine();
            sb.AppendLine("COLUNA ACAO (obrigatoria em todos os eventos)");
            sb.AppendLine("----------------------------------------------");
            sb.AppendLine("Cada linha da planilha precisa ter a coluna ACAO preenchida:");
            sb.AppendLine();
            sb.AppendLine("  ENVIAR  -> Envio original (primeira vez que esse dado e");
            sb.AppendLine("             enviado). A coluna NrRecibo sera preenchida");
            sb.AppendLine("             automaticamente apos o envio ser aceito.");
            sb.AppendLine();
            sb.AppendLine("  ALTERAR -> Retificacao de um envio ja aceito pela Receita.");
            sb.AppendLine("             Corrija os valores na linha da planilha e");
            sb.AppendLine("             mantenha o NrRecibo do envio original.");
            sb.AppendLine("             A coluna NrRecibo e OBRIGATORIA para ALTERAR.");
            sb.AppendLine();
            sb.AppendLine("  EXCLUIR -> Exclui um envio ja aceito (gera evento R-9000).");
            sb.AppendLine("             A coluna NrRecibo tambem e OBRIGATORIA.");
            sb.AppendLine();
            sb.AppendLine("NrRecibo (coluna automatica - nao apague)");
            sb.AppendLine("------------------------------------------");
            sb.AppendLine("Apos cada envio aceito, o recibo e gravado automaticamente");
            sb.AppendLine("na linha correspondente da planilha. Esse numero e necessario");
            sb.AppendLine("para retificar (ALTERAR) ou excluir o evento no futuro.");
            sb.AppendLine("Nao apague essa coluna apos o envio.");
            sb.AppendLine();
            sb.AppendLine("PROTECAO CONTRA DUPLICIDADE");
            sb.AppendLine("----------------------------");
            sb.AppendLine("A tool guarda o historico de eventos enviados. Se voce rodar");
            sb.AppendLine("a planilha duas vezes com as mesmas linhas marcadas como");
            sb.AppendLine("ENVIAR, a segunda execucao ignora as linhas ja enviadas e");
            sb.AppendLine("exibe um aviso no LOG. Isso evita duplicidade no eCAC.");
            sb.AppendLine();
            sb.AppendLine("ERROS MAIS COMUNS");
            sb.AppendLine("------------------");
            sb.AppendLine("- 'R-1000 nao encontrado': envie o R-1000 do CNPJ primeiro.");
            sb.AppendLine("- 'nrRecibo ausente': para ALTERAR/EXCLUIR, a coluna");
            sb.AppendLine("  NrRecibo precisa estar preenchida com o recibo original.");
            sb.AppendLine("- 'CPF/CNPJ invalido': verifique os digitos verificadores.");
            sb.AppendLine("- 'dtFG fora do perApur': a data do fato gerador deve ser");
            sb.AppendLine("  do mesmo mes/ano do periodo de apuracao.");
            sb.AppendLine("- 'Acao nao definida': preencha a coluna ACAO em toda linha.");
            sb.AppendLine("- 'Certificado invalido': confira o arquivo .pfx e a senha.");
            sb.AppendLine();
            sb.AppendLine("PRECISA DE AJUDA?");
            sb.AppendLine("------------------");
            sb.AppendLine("Clique em [Copiar LOG], cole em um e-mail e envie ao T.I.");
            var msg = sb.ToString();

            using var dlg = new Form
            {
                Text            = "Ajuda / Como usar",
                Size            = new Size(620, 620),
                MinimumSize     = new Size(480, 400),
                StartPosition   = FormStartPosition.CenterParent,
                FormBorderStyle = FormBorderStyle.Sizable,
                MaximizeBox     = true,
                MinimizeBox     = false,
            };

            var rtb = new RichTextBox
            {
                Dock        = DockStyle.Fill,
                ReadOnly    = true,
                Text        = msg,
                Font        = new Font("Consolas", 9.5f),
                BackColor   = System.Drawing.Color.White,
                BorderStyle = BorderStyle.None,
                ScrollBars  = RichTextBoxScrollBars.Vertical,
                WordWrap    = true,
            };

            var btnOk = new Button
            {
                Text        = "Fechar",
                Dock        = DockStyle.Bottom,
                Height      = 34,
                DialogResult = DialogResult.OK,
            };

            dlg.Controls.Add(rtb);
            dlg.Controls.Add(btnOk);
            dlg.AcceptButton = btnOk;
            dlg.ShowDialog(this);
        }

        private void btnCreditos_Click(object sender, EventArgs e)
        {
            var sb = new StringBuilder();

            sb.AppendLine("Assinador REINF - MLEGATE");
            sb.AppendLine($"Versão {Application.ProductVersion}");
            sb.AppendLine($"© {DateTime.Now.Year} MLEGATE. Todos os direitos reservados.");
            sb.AppendLine(new string('—', 30));

            sb.AppendLine("👥 Equipe");
            sb.AppendLine("• Pedro Ruvieri Cavariani (Lead) — arquitetura e refatoração do projeto; implementação dos eventos R-1000, R-2010, R-4010 e R-4020; assinatura digital, envio/consulta, deduplicação e melhorias de UX.");
            sb.AppendLine("• Felipe Ferreira — protótipo inicial e estudos de integração com eSocial/REINF; fundamentos do transporte e chamadas de serviço.");
            sb.AppendLine("• Paulo Jesus — suporte de UI/UX: fluxo de seleção da planilha e ajustes no formulário de entrada.");
            sb.AppendLine();

            sb.AppendLine("⚖️ Aviso de uso");
            sb.AppendLine("Este software foi desenvolvido para uso interno da MLEGATE. É vedada a distribuição, revenda ou disponibilização a terceiros sem autorização.");
            sb.AppendLine("Fornecido \"no estado em que se encontra\", sem garantias de qualquer tipo, expressas ou implícitas. A conformidade dos dados enviados ao eSocial/REINF é de responsabilidade do usuário/empresa.");
            sb.AppendLine("Quaisquer logs ou dados tratados devem seguir as políticas internas de segurança e confidencialidade.");

            MessageBox.Show(this, sb.ToString(), "Créditos", MessageBoxButtons.OK, MessageBoxIcon.Information);
        }


        // === Botão "Esquecer envios desta planilha" ===
        private void btnEsquecer_Click(object sender, EventArgs e)
        {
            try
            {
                var msg =
                    "Este botão apaga da MEMÓRIA LOCAL do aplicativo as chaves de envios desta planilha (aba atual), " +
                    "apenas para o AMBIENTE SELECIONADO (Homologação/Produção).\n\n" +
                    "Use SOMENTE quando:\n" +
                    "• Você JÁ EXCLUIU o evento no eCAC (a Receita já processou o R-9000 lá), E\n" +
                    "• Você quer reenviar AS MESMAS LINHAS (mesmos dados) que antes estavam bloqueadas como 'já enviadas'.\n\n" +
                    "Dicas:\n" +
                    "• Se você alterou algum dado que MUDA a chave de negócio, NÃO precisa usar este botão.\n" +
                    "• Se deseja esquecer apenas algumas linhas, deixe na planilha somente essas linhas antes de continuar.\n\n" +
                    $"Ambiente atual: {(cmbAmb.SelectedIndex == 1 ? "PRODUÇÃO" : "HOMOLOGAÇÃO")}\n\n" +
                    "Deseja continuar e apagar as chaves locais destes envios?";

                var confirm = MessageBox.Show(
                    this, msg, "Esquecer envios desta planilha",
                    MessageBoxButtons.YesNo, MessageBoxIcon.Warning, MessageBoxDefaultButton.Button2
                );
                if (confirm != DialogResult.Yes)
                {
                    Info("Operação cancelada pelo usuário.");
                    return;
                }

                if (!File.Exists(txtExcel.Text))
                {
                    Warn("Selecione uma planilha válida para recalcular as chaves.");
                    return;
                }

                var eventType = ToEventKey((cmbAba.SelectedItem as string) ?? txtAba.Text);
                var keys = new List<string>();

                // --- helper local para cobrir chaves antigas (R-4020 sem DARF) ---
                string LegacyKey4020Local(Row4020 r)
                {
                    var contrib = ParseUtil.OnlyDigits(r.CnpjContrib);
                    var per = ParseUtil.ToYearMonth(r.PerApur);
                    var estab = ParseUtil.OnlyDigits(r.CnpjEstab);
                    var benef = ParseUtil.OnlyDigits(r.CnpjBenef);
                    var dtfg = ParseUtil.ParseDate(ParseUtil.CleanInvisibles(r.DtFg)).ToString("yyyy-MM-dd");
                    var nat = ParseUtil.OnlyDigits(r.NatRend);
                    var bruto = ParseUtil.MoneyToBR(r.VlrRend, 2);
                    return $"R4020|{contrib}|{per}|{estab}|{benef}|{dtfg}|{nat}|{bruto}";
                }

                switch (eventType)
                {
                    case "R4010":
                        foreach (var r in ExcelReader4010.Load(txtExcel.Text, "R4010", this))
                            keys.Add(EventKeys.Key4010(r));
                        break;

                    case "R4020":
                        foreach (var r in ExcelReader4020.Load(txtExcel.Text, "R4020", this))
                        {
                            // adiciona a chave nova (com DARF) e a legada (sem DARF)
                            keys.Add(EventKeys.Key4020(r));
                            keys.Add(LegacyKey4020Local(r));
                        }
                        break;

                    case "R2010":
                        foreach (var r in ExcelReader2010.Load(txtExcel.Text, "R2010", this))
                            keys.Add(EventKeys.Key2010(r));
                        break;

                    case "R1000":
                        foreach (var r in ExcelReaderR1000.Load(txtExcel.Text, "R1000", this))
                            keys.Add(EventKeys.KeyR1000(r));
                        break;

                    default:
                        Warn("Aba/tipo de evento inválido para esquecer chaves.");
                        return;
                }

                // >>> CORREÇÃO DE AMBIENTE <<<
                // Usa o ambiente SELECIONADO no combo, sem depender do último envio (_producao).
                var producaoSelecionada = (cmbAmb.SelectedIndex == 1);
                var _oldProducao = _producao;
                _producao = producaoSelecionada;       // troca temporária para que CurrentDedup aponte para o arquivo certo
                var removed = CurrentDedup.RemoveKeys(keys);
                _producao = _oldProducao;              // restaura o valor anterior
                                                       // >>> FIM CORREÇÃO <<<

                Success($"Esquecimento concluído: {removed} chave(s) removida(s) do dedup de {(producaoSelecionada ? "PRODUÇÃO" : "HOMOLOGAÇÃO")}.");
                if (removed == 0)
                    Info("Nenhuma chave desta planilha estava registrada para o ambiente atual.");
            }
            catch (Exception ex)
            {
                Error("Falha ao esquecer chaves: " + ex.Message);
                Debug(ex.ToString());
            }
        }
        


    }
}
