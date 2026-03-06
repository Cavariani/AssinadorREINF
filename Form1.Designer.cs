//using System;
//using System.Windows.Forms;

//namespace REINFSignerPedroV2
//{
//    partial class Form1
//    {
//        private System.ComponentModel.IContainer _components = null;

//        private TextBox txtExcel;
//        private Button btnExcel;
//        private TextBox txtAba;
//        private TextBox txtOut;
//        private Button btnOut;
//        private CheckBox chkAssinarEnviar;
//        private TextBox txtPfx;
//        private Button btnPfx;
//        private TextBox txtPwd;
//        private ComboBox cmbAmb;
//        private Button btnGerar;
//        private RichTextBox rtbLog;

//        protected override void Dispose(bool disposing)
//        {
//            if (disposing && (_components != null)) _components.Dispose();
//            base.Dispose(disposing);
//        }

//        private void InitializeComponent()
//        {
//            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form1));
//            txtExcel = new TextBox();
//            btnExcel = new Button();
//            txtAba = new TextBox();
//            txtOut = new TextBox();
//            btnOut = new Button();
//            chkAssinarEnviar = new CheckBox();
//            txtPfx = new TextBox();
//            btnPfx = new Button();
//            txtPwd = new TextBox();
//            cmbAmb = new ComboBox();
//            btnGerar = new Button();
//            rtbLog = new RichTextBox();
//            pictureBox1 = new PictureBox();
//            btnCopiarLog = new Button();
//            btnLimparLog = new Button();
//            textBox3 = new TextBox();
//            textBox2 = new TextBox();
//            textBox4 = new TextBox();
//            btnAjuda = new Button();
//            btnCreditos = new Button();
//            textBox1 = new TextBox();
//            progressBar1 = new ProgressBar();
//            btnEsquecer = new Button();
//            ((System.ComponentModel.ISupportInitialize)pictureBox1).BeginInit();
//            SuspendLayout();
//            // 
//            // txtExcel
//            // 
//            txtExcel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
//            txtExcel.BackColor = Color.FromArgb(255, 128, 0);
//            txtExcel.Location = new Point(12, 12);
//            txtExcel.Name = "txtExcel";
//            txtExcel.Size = new Size(1189, 27);
//            txtExcel.TabIndex = 0;
//            txtExcel.Text = "Caminho da Planilha";
//            // 
//            // btnExcel
//            // 
//            btnExcel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
//            btnExcel.Location = new Point(1207, 12);
//            btnExcel.Name = "btnExcel";
//            btnExcel.Size = new Size(90, 27);
//            btnExcel.TabIndex = 1;
//            btnExcel.Text = "Planilha…";
//            btnExcel.Click += btnExcel_Click;
//            // 
//            // txtAba
//            // 
//            txtAba.BackColor = SystemColors.HighlightText;
//            txtAba.Font = new Font("Segoe UI", 10.8F, FontStyle.Bold, GraphicsUnit.Point, 0);
//            txtAba.Location = new Point(118, 174);
//            txtAba.Name = "txtAba";
//            txtAba.PlaceholderText = "Nome da aba (ex: R4010)";
//            txtAba.Size = new Size(798, 31);
//            txtAba.TabIndex = 2;
//            txtAba.Text = "R4010";
//            txtAba.TextChanged += txtAba_TextChanged;
//            // 
//            // txtOut
//            // 
//            txtOut.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
//            txtOut.BackColor = Color.FromArgb(255, 128, 0);
//            txtOut.Location = new Point(12, 96);
//            txtOut.Name = "txtOut";
//            txtOut.Size = new Size(1189, 27);
//            txtOut.TabIndex = 3;
//            // 
//            // btnOut
//            // 
//            btnOut.Anchor = AnchorStyles.Top | AnchorStyles.Right;
//            btnOut.Location = new Point(1207, 96);
//            btnOut.Name = "btnOut";
//            btnOut.Size = new Size(90, 27);
//            btnOut.TabIndex = 4;
//            btnOut.Text = "Saída…";
//            btnOut.Click += btnOut_Click;
//            // 
//            // chkAssinarEnviar
//            // 
//            chkAssinarEnviar.BackColor = Color.White;
//            chkAssinarEnviar.Checked = true;
//            chkAssinarEnviar.CheckState = CheckState.Checked;
//            chkAssinarEnviar.Font = new Font("Segoe UI Semibold", 10F, FontStyle.Bold);
//            chkAssinarEnviar.Location = new Point(302, 218);
//            chkAssinarEnviar.Name = "chkAssinarEnviar";
//            chkAssinarEnviar.Size = new Size(158, 34);
//            chkAssinarEnviar.TabIndex = 5;
//            chkAssinarEnviar.Text = "Assinar e Enviar";
//            chkAssinarEnviar.UseVisualStyleBackColor = false;
//            // 
//            // txtPfx
//            // 
//            txtPfx.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
//            txtPfx.BackColor = Color.FromArgb(255, 128, 0);
//            txtPfx.Location = new Point(12, 54);
//            txtPfx.Name = "txtPfx";
//            txtPfx.PlaceholderText = "Caminho do .pfx";
//            txtPfx.Size = new Size(1189, 27);
//            txtPfx.TabIndex = 6;
//            txtPfx.Text = "Caminho do .pfx";
//            // 
//            // btnPfx
//            // 
//            btnPfx.Anchor = AnchorStyles.Top | AnchorStyles.Right;
//            btnPfx.Location = new Point(1207, 54);
//            btnPfx.Name = "btnPfx";
//            btnPfx.Size = new Size(90, 28);
//            btnPfx.TabIndex = 7;
//            btnPfx.Text = "Pfx...";
//            btnPfx.Click += btnPfx_Click;
//            // 
//            // txtPwd
//            // 
//            txtPwd.Anchor = AnchorStyles.Top | AnchorStyles.Right;
//            txtPwd.BackColor = Color.FromArgb(255, 128, 0);
//            txtPwd.Font = new Font("Segoe UI", 10.8F, FontStyle.Bold);
//            txtPwd.Location = new Point(118, 217);
//            txtPwd.Name = "txtPwd";
//            txtPwd.PlaceholderText = "Senha";
//            txtPwd.Size = new Size(178, 31);
//            txtPwd.TabIndex = 8;
//            txtPwd.UseSystemPasswordChar = true;
//            // 
//            // cmbAmb
//            // 
//            cmbAmb.Anchor = AnchorStyles.Top | AnchorStyles.Right;
//            cmbAmb.BackColor = Color.FromArgb(255, 128, 0);
//            cmbAmb.DropDownStyle = ComboBoxStyle.DropDownList;
//            cmbAmb.Font = new Font("Segoe UI", 10.8F);
//            cmbAmb.Location = new Point(118, 132);
//            cmbAmb.Name = "cmbAmb";
//            cmbAmb.Size = new Size(798, 33);
//            cmbAmb.TabIndex = 9;
//            // 
//            // btnGerar
//            // 
//            btnGerar.Anchor = AnchorStyles.Top | AnchorStyles.Right;
//            btnGerar.BackColor = Color.White;
//            btnGerar.Font = new Font("Segoe UI", 13.8F, FontStyle.Bold, GraphicsUnit.Point, 0);
//            btnGerar.ForeColor = Color.Coral;
//            btnGerar.Location = new Point(922, 132);
//            btnGerar.Name = "btnGerar";
//            btnGerar.Size = new Size(375, 124);
//            btnGerar.TabIndex = 11;
//            btnGerar.Text = "Gerar Assinaturas";
//            btnGerar.UseVisualStyleBackColor = false;
//            btnGerar.Click += btnGerar_Click;
//            // 
//            // rtbLog
//            // 
//            rtbLog.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
//            rtbLog.BackColor = Color.Gainsboro;
//            rtbLog.Font = new Font("Segoe UI", 10.2F, FontStyle.Bold, GraphicsUnit.Point, 0);
//            rtbLog.Location = new Point(12, 295);
//            rtbLog.Name = "rtbLog";
//            rtbLog.ReadOnly = true;
//            rtbLog.Size = new Size(1285, 280);
//            rtbLog.TabIndex = 12;
//            rtbLog.Text = "";
//            // 
//            // pictureBox1
//            // 
//            pictureBox1.BackgroundImageLayout = ImageLayout.None;
//            pictureBox1.Cursor = Cursors.No;
//            pictureBox1.Image = (Image)resources.GetObject("pictureBox1.Image");
//            pictureBox1.Location = new Point(12, 613);
//            pictureBox1.Name = "pictureBox1";
//            pictureBox1.Size = new Size(1285, 108);
//            pictureBox1.SizeMode = PictureBoxSizeMode.Zoom;
//            pictureBox1.TabIndex = 13;
//            pictureBox1.TabStop = false;
//            // 
//            // btnCopiarLog
//            // 
//            btnCopiarLog.BackColor = Color.White;
//            btnCopiarLog.Font = new Font("Segoe UI Semibold", 9F, FontStyle.Bold | FontStyle.Italic, GraphicsUnit.Point, 0);
//            btnCopiarLog.ForeColor = Color.Coral;
//            btnCopiarLog.Location = new Point(1075, 617);
//            btnCopiarLog.Name = "btnCopiarLog";
//            btnCopiarLog.Size = new Size(222, 47);
//            btnCopiarLog.TabIndex = 14;
//            btnCopiarLog.Text = "Copiar LOG";
//            btnCopiarLog.UseVisualStyleBackColor = false;
//            btnCopiarLog.Click += btnCopiarLog_Click;
//            // 
//            // btnLimparLog
//            // 
//            btnLimparLog.Font = new Font("Segoe UI Semibold", 9F, FontStyle.Bold | FontStyle.Italic, GraphicsUnit.Point, 0);
//            btnLimparLog.ForeColor = Color.Coral;
//            btnLimparLog.Location = new Point(1075, 667);
//            btnLimparLog.Name = "btnLimparLog";
//            btnLimparLog.Size = new Size(222, 47);
//            btnLimparLog.TabIndex = 15;
//            btnLimparLog.Text = "Limpar LOG";
//            btnLimparLog.UseVisualStyleBackColor = true;
//            btnLimparLog.Click += btnLimparLog_Click;
//            // 
//            // textBox3
//            // 
//            textBox3.BackColor = Color.White;
//            textBox3.BorderStyle = BorderStyle.None;
//            textBox3.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
//            textBox3.ForeColor = Color.FromArgb(255, 128, 0);
//            textBox3.Location = new Point(12, 174);
//            textBox3.Name = "textBox3";
//            textBox3.Size = new Size(100, 25);
//            textBox3.TabIndex = 17;
//            textBox3.Text = "Evento:";
//            // 
//            // textBox2
//            // 
//            textBox2.BackColor = Color.White;
//            textBox2.BorderStyle = BorderStyle.None;
//            textBox2.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
//            textBox2.ForeColor = Color.FromArgb(255, 128, 0);
//            textBox2.Location = new Point(12, 132);
//            textBox2.Name = "textBox2";
//            textBox2.Size = new Size(100, 25);
//            textBox2.TabIndex = 18;
//            textBox2.Text = "Ambiente:";
//            // 
//            // textBox4
//            // 
//            textBox4.BackColor = Color.White;
//            textBox4.BorderStyle = BorderStyle.None;
//            textBox4.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
//            textBox4.ForeColor = Color.FromArgb(255, 128, 0);
//            textBox4.Location = new Point(12, 220);
//            textBox4.Name = "textBox4";
//            textBox4.Size = new Size(66, 25);
//            textBox4.TabIndex = 19;
//            textBox4.Text = "Senha:";
//            // 
//            // btnAjuda
//            // 
//            btnAjuda.Font = new Font("Segoe UI", 9F, FontStyle.Bold, GraphicsUnit.Point, 0);
//            btnAjuda.ForeColor = Color.MediumSlateBlue;
//            btnAjuda.Location = new Point(454, 211);
//            btnAjuda.Name = "btnAjuda";
//            btnAjuda.Size = new Size(462, 45);
//            btnAjuda.TabIndex = 21;
//            btnAjuda.Text = "AJUDA | COMO UTILIZAR";
//            btnAjuda.UseMnemonic = false;
//            btnAjuda.UseVisualStyleBackColor = true;
//            btnAjuda.Click += btnAjuda_Click;
//            // 
//            // btnCreditos
//            // 
//            btnCreditos.Font = new Font("Arial", 7.8F, FontStyle.Bold, GraphicsUnit.Point, 0);
//            btnCreditos.ForeColor = Color.Coral;
//            btnCreditos.Location = new Point(12, 617);
//            btnCreditos.Name = "btnCreditos";
//            btnCreditos.Size = new Size(111, 97);
//            btnCreditos.TabIndex = 22;
//            btnCreditos.Text = "Créditos";
//            btnCreditos.UseVisualStyleBackColor = true;
//            btnCreditos.Click += btnCreditos_Click;
//            // 
//            // textBox1
//            // 
//            textBox1.BorderStyle = BorderStyle.None;
//            textBox1.Font = new Font("Segoe UI", 12F, FontStyle.Bold, GraphicsUnit.Point, 0);
//            textBox1.ForeColor = Color.Coral;
//            textBox1.Location = new Point(12, 262);
//            textBox1.Name = "textBox1";
//            textBox1.Size = new Size(1285, 27);
//            textBox1.TabIndex = 23;
//            textBox1.Text = "↓ LOG ↓";
//            textBox1.TextAlign = HorizontalAlignment.Center;
//            // 
//            // progressBar1
//            // 
//            progressBar1.Location = new Point(12, 578);
//            progressBar1.Name = "progressBar1";
//            progressBar1.Size = new Size(1285, 29);
//            progressBar1.TabIndex = 24;
//            // 
//            // btnEsquecer
//            // 
//            btnEsquecer.BackColor = Color.White;
//            btnEsquecer.Font = new Font("Segoe UI Semibold", 9F, FontStyle.Bold, GraphicsUnit.Point, 0);
//            btnEsquecer.ForeColor = Color.Black;
//            btnEsquecer.Location = new Point(922, 260);
//            btnEsquecer.Name = "btnEsquecer";
//            btnEsquecer.Size = new Size(375, 29);
//            btnEsquecer.TabIndex = 25;
//            btnEsquecer.Text = "Esquecer Envios dessa Planilha";
//            btnEsquecer.UseVisualStyleBackColor = false;
//            btnEsquecer.Click += btnEsquecer_Click;
//            // 
//            // Form1
//            // 
//            AutoScaleDimensions = new SizeF(8F, 20F);
//            AutoScaleMode = AutoScaleMode.Font;
//            BackColor = Color.White;
//            ClientSize = new Size(1309, 726);
//            Controls.Add(btnEsquecer);
//            Controls.Add(progressBar1);
//            Controls.Add(textBox1);
//            Controls.Add(btnCreditos);
//            Controls.Add(btnAjuda);
//            Controls.Add(textBox4);
//            Controls.Add(textBox2);
//            Controls.Add(textBox3);
//            Controls.Add(btnLimparLog);
//            Controls.Add(btnCopiarLog);
//            Controls.Add(pictureBox1);
//            Controls.Add(txtExcel);
//            Controls.Add(btnExcel);
//            Controls.Add(txtAba);
//            Controls.Add(txtOut);
//            Controls.Add(btnOut);
//            Controls.Add(chkAssinarEnviar);
//            Controls.Add(txtPfx);
//            Controls.Add(btnPfx);
//            Controls.Add(txtPwd);
//            Controls.Add(cmbAmb);
//            Controls.Add(btnGerar);
//            Controls.Add(rtbLog);
//            ForeColor = SystemColors.ControlText;
//            FormBorderStyle = FormBorderStyle.FixedToolWindow;
//            Name = "Form1";
//            Text = "MLEGATE - Assinador de REINF";
//            ((System.ComponentModel.ISupportInitialize)pictureBox1).EndInit();
//            ResumeLayout(false);
//            PerformLayout();
//        }
//        private PictureBox pictureBox1;
//        private Button btnCopiarLog;
//        private Button btnLimparLog;
//        private TextBox textBox3;
//        private TextBox textBox2;
//        private TextBox textBox4;
//        private Button btnAjuda;
//        private Button btnCreditos;
//        private TextBox textBox1;
//        private ProgressBar progressBar1;
//        private Button btnEsquecer;
//    }
//}


//DESIGNER NOVO (PATCH DE RETIFICAÇÃO)
using System;
using System.Windows.Forms;

namespace REINFSignerPedroV2
{
    partial class Form1
    {
        private System.ComponentModel.IContainer _components = null;

        private TextBox txtExcel;
        private Button btnExcel;
        private TextBox txtPfx;
        private Button btnPfx;
        private TextBox txtOut;
        private Button btnOut;
        private ComboBox cmbAmb;
        private ComboBox cmbAba;
        private TextBox txtAba;
        private TextBox txtPwd;
        private CheckBox chkAssinarEnviar;

        private Button btnGerar;
        private Button btnAjuda;
        private Button btnEsquecer;
        private RichTextBox rtbLog;
        private ProgressBar progressBar1;
        private Button btnCopiarLog;
        private Button btnLimparLog;
        private PictureBox pictureBox1;
        private Button btnCreditos;
        private TextBox textBox1;
        private TextBox textBox2;
        private TextBox textBox3;
        private TextBox textBox4;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (_components != null)) _components.Dispose();
            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources =
                new System.ComponentModel.ComponentResourceManager(typeof(Form1));

            txtExcel = new TextBox();
            btnExcel = new Button();
            txtPfx = new TextBox();
            btnPfx = new Button();
            txtOut = new TextBox();
            btnOut = new Button();
            cmbAmb = new ComboBox();
            cmbAba = new ComboBox();
            txtAba = new TextBox();
            txtPwd = new TextBox();
            chkAssinarEnviar = new CheckBox();
            btnGerar = new Button();
            btnAjuda = new Button();
            btnEsquecer = new Button();
            rtbLog = new RichTextBox();
            progressBar1 = new ProgressBar();
            btnCopiarLog = new Button();
            btnLimparLog = new Button();
            pictureBox1 = new PictureBox();
            btnCreditos = new Button();
            textBox1 = new TextBox();
            textBox2 = new TextBox();
            textBox3 = new TextBox();
            textBox4 = new TextBox();

            ((System.ComponentModel.ISupportInitialize)pictureBox1).BeginInit();
            SuspendLayout();

            // Paleta original
            var orange = Color.FromArgb(255, 128, 0);
            var white = Color.White;
            var coral = Color.Coral;
            var mBlue = Color.MediumSlateBlue;
            var gainsboro = Color.Gainsboro;

            // Fontes
            var fntMain = new Font("Segoe UI", 10.2f, FontStyle.Regular);
            var fntBold = new Font("Segoe UI", 10.2f, FontStyle.Bold);
            var fntLabel = new Font("Segoe UI", 11f, FontStyle.Bold);
            var fntLog = new Font("Consolas", 10f, FontStyle.Bold);
            var fntGerar = new Font("Segoe UI", 13.8f, FontStyle.Bold);
            var fntSmall = new Font("Segoe UI", 9f, FontStyle.Bold | FontStyle.Italic);

            // Medidas
            const int M = 12;
            const int FORM_W = 1309;
            const int BROWSE_W = 90;
            const int ROW_H = 28;
            const int GAP = 6;
            const int LABEL_W = 100;
            const int GERAR_W = 375;
            const int GERAR_X = FORM_W - M - GERAR_W;           // 922
            const int CTRL_W = GERAR_X - M - GAP;              // 895
            const int FILE_W = FORM_W - M * 2 - BROWSE_W - GAP;// 1189

            int y = M;

            // ── Planilha ─────────────────────────────────────────────
            txtExcel.BackColor = orange; txtExcel.ForeColor = white;
            txtExcel.Font = fntMain; txtExcel.BorderStyle = BorderStyle.None;
            txtExcel.Text = "Caminho da Planilha";
            txtExcel.Location = new Point(M, y);
            txtExcel.Size = new Size(FILE_W, ROW_H);
            txtExcel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            btnExcel.Font = new Font("Segoe UI", 9.5f);
            btnExcel.Location = new Point(M + FILE_W + GAP, y);
            btnExcel.Size = new Size(BROWSE_W, ROW_H);
            btnExcel.Text = "Planilha…";
            btnExcel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnExcel.Click += btnExcel_Click;

            y += ROW_H + GAP;

            // ── PFX ──────────────────────────────────────────────────
            txtPfx.BackColor = orange; txtPfx.ForeColor = white;
            txtPfx.Font = fntMain; txtPfx.BorderStyle = BorderStyle.None;
            txtPfx.Text = "Caminho do .pfx";
            txtPfx.PlaceholderText = "Caminho do certificado .pfx";
            txtPfx.Location = new Point(M, y);
            txtPfx.Size = new Size(FILE_W, ROW_H);
            txtPfx.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            btnPfx.Font = new Font("Segoe UI", 9.5f);
            btnPfx.Location = new Point(M + FILE_W + GAP, y);
            btnPfx.Size = new Size(BROWSE_W, ROW_H);
            btnPfx.Text = "Pfx…";
            btnPfx.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnPfx.Click += btnPfx_Click;

            y += ROW_H + GAP;

            // ── Saída ────────────────────────────────────────────────
            txtOut.BackColor = orange; txtOut.ForeColor = white;
            txtOut.Font = fntMain; txtOut.BorderStyle = BorderStyle.None;
            txtOut.Location = new Point(M, y);
            txtOut.Size = new Size(FILE_W, ROW_H);
            txtOut.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            btnOut.Font = new Font("Segoe UI", 9.5f);
            btnOut.Location = new Point(M + FILE_W + GAP, y);
            btnOut.Size = new Size(BROWSE_W, ROW_H);
            btnOut.Text = "Saída…";
            btnOut.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnOut.Click += btnOut_Click;

            y += ROW_H + 14;

            // ── Botão GERAR (direita, cobre Ambiente+Evento+Senha) ───
            int gerarH = ROW_H * 3 + GAP * 2 + 20;
            btnGerar.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnGerar.Location = new Point(GERAR_X, y);
            btnGerar.Size = new Size(GERAR_W, gerarH);
            btnGerar.Font = fntGerar;
            btnGerar.BackColor = white;
            btnGerar.ForeColor = coral;
            btnGerar.Text = "Gerar Assinaturas";
            btnGerar.UseVisualStyleBackColor = false;
            btnGerar.Cursor = Cursors.Hand;
            btnGerar.Click += btnGerar_Click;

            // ── Ambiente ─────────────────────────────────────────────
            textBox2.Font = fntLabel; textBox2.ForeColor = orange;
            textBox2.BackColor = white; textBox2.BorderStyle = BorderStyle.None;
            textBox2.ReadOnly = true; textBox2.TabStop = false;
            textBox2.Text = "Ambiente:";
            textBox2.Location = new Point(M, y + 5);
            textBox2.Size = new Size(LABEL_W, 24);

            cmbAmb.Location = new Point(M + LABEL_W, y);
            cmbAmb.Size = new Size(CTRL_W - LABEL_W, ROW_H + 4);
            cmbAmb.Font = fntMain;
            cmbAmb.BackColor = orange;
            cmbAmb.ForeColor = white;
            cmbAmb.FlatStyle = FlatStyle.Flat;
            cmbAmb.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbAmb.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;

            y += ROW_H + GAP + 6;

            // ── Evento ───────────────────────────────────────────────
            textBox3.Font = fntLabel; textBox3.ForeColor = orange;
            textBox3.BackColor = white; textBox3.BorderStyle = BorderStyle.None;
            textBox3.ReadOnly = true; textBox3.TabStop = false;
            textBox3.Text = "Evento:";
            textBox3.Location = new Point(M, y + 5);
            textBox3.Size = new Size(LABEL_W, 24);

            txtAba.Visible = false;
            txtAba.Location = new Point(0, 0);
            txtAba.Size = new Size(1, 1);
            txtAba.Text = "R4010";
            txtAba.TextChanged += txtAba_TextChanged;

            cmbAba.Location = new Point(M + LABEL_W, y);
            cmbAba.Size = new Size(CTRL_W - LABEL_W, ROW_H + 4);
            cmbAba.Font = fntMain;
            cmbAba.BackColor = white;
            cmbAba.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbAba.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            cmbAba.Items.AddRange(new object[] {
                "R4010 - Beneficiário Pessoa Física",
                "R4020 - Pagamentos Pessoa Jurídica",
                "R2010 - Serviços Tomados (CPRB)",
                "R1000 - Cadastro de Contribuinte",
            });
            cmbAba.SelectedIndex = 0;

            y += ROW_H + GAP + 6;

            // ── Senha + checkboxes + ajuda ────────────────────────────
            textBox4.Font = fntLabel; textBox4.ForeColor = orange;
            textBox4.BackColor = white; textBox4.BorderStyle = BorderStyle.None;
            textBox4.ReadOnly = true; textBox4.TabStop = false;
            textBox4.Text = "Senha:";
            textBox4.Location = new Point(M, y + 6);
            textBox4.Size = new Size(LABEL_W, 24);

            txtPwd.Location = new Point(M + LABEL_W, y);
            txtPwd.Size = new Size(175, ROW_H + 4);
            txtPwd.Font = fntBold;
            txtPwd.BackColor = orange;
            txtPwd.ForeColor = white;
            txtPwd.BorderStyle = BorderStyle.Fixed3D;
            txtPwd.UseSystemPasswordChar = true;
            txtPwd.PlaceholderText = "Senha";

            int chkX = M + LABEL_W + 175 + 10;

            chkAssinarEnviar.Location = new Point(chkX, y + 3);
            chkAssinarEnviar.Size = new Size(158, 30);
            chkAssinarEnviar.Font = fntBold;
            chkAssinarEnviar.ForeColor = Color.Black;
            chkAssinarEnviar.BackColor = white;
            chkAssinarEnviar.Text = "Assinar e Enviar";
            chkAssinarEnviar.Checked = true;
            chkAssinarEnviar.UseVisualStyleBackColor = false;



            int ajudaX = chkX + 166 + 146;
            btnAjuda.Location = new Point(ajudaX, y);
            btnAjuda.Size = new Size(GERAR_X - ajudaX - GAP, ROW_H + 4);
            btnAjuda.Font = new Font("Segoe UI", 9f, FontStyle.Bold);
            btnAjuda.ForeColor = mBlue;
            btnAjuda.BackColor = white;
            btnAjuda.Text = "AJUDA | COMO UTILIZAR";
            btnAjuda.UseMnemonic = false;
            btnAjuda.Cursor = Cursors.Hand;
            btnAjuda.Click += btnAjuda_Click;

            y += ROW_H + GAP + 10;

            // ── Esquecer (sob o GERAR) ────────────────────────────────
            btnEsquecer.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnEsquecer.Location = new Point(GERAR_X, y - 8);
            btnEsquecer.Size = new Size(GERAR_W, 26);
            btnEsquecer.Font = new Font("Segoe UI Semibold", 9f, FontStyle.Bold);
            btnEsquecer.ForeColor = Color.Black;
            btnEsquecer.BackColor = white;
            btnEsquecer.Text = "Esquecer Envios dessa Planilha";
            btnEsquecer.UseVisualStyleBackColor = false;
            btnEsquecer.Click += btnEsquecer_Click;

            // ── ↓ LOG ↓ ───────────────────────────────────────────────
            textBox1.Font = new Font("Segoe UI", 12f, FontStyle.Bold);
            textBox1.ForeColor = coral;
            textBox1.BackColor = white;
            textBox1.BorderStyle = BorderStyle.None;
            textBox1.ReadOnly = true; textBox1.TabStop = false;
            textBox1.Text = "↓ LOG ↓";
            textBox1.TextAlign = HorizontalAlignment.Center;
            textBox1.Location = new Point(M, y);
            textBox1.Size = new Size(FORM_W - M * 2, 26);
            textBox1.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            y += 30;

            // ── Log ───────────────────────────────────────────────────
            rtbLog.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            rtbLog.Location = new Point(M, y);
            rtbLog.Size = new Size(FORM_W - M * 2, 278);
            rtbLog.Font = fntLog;
            rtbLog.BackColor = gainsboro;
            rtbLog.ForeColor = Color.Black;
            rtbLog.BorderStyle = BorderStyle.Fixed3D;
            rtbLog.ReadOnly = true;
            rtbLog.ScrollBars = RichTextBoxScrollBars.Vertical;
            y += 278 + GAP;

            // ── ProgressBar ───────────────────────────────────────────
            progressBar1.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            progressBar1.Location = new Point(M, y);
            progressBar1.Size = new Size(FORM_W - M * 2, 26);
            y += 32;

            // ── Rodapé ────────────────────────────────────────────────
            int footerY = y;
            int footerH = 108;

            btnCreditos.Anchor = AnchorStyles.Bottom | AnchorStyles.Left;
            btnCreditos.Location = new Point(M, footerY + (footerH - 68) / 2);
            btnCreditos.Size = new Size(111, 68);
            btnCreditos.Font = new Font("Arial", 7.8f, FontStyle.Bold);
            btnCreditos.ForeColor = coral;
            btnCreditos.Text = "Créditos";
            btnCreditos.UseVisualStyleBackColor = true;
            btnCreditos.Click += btnCreditos_Click;

            pictureBox1.Anchor = AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            pictureBox1.Location = new Point(M + 120, footerY);
            pictureBox1.Size = new Size(FORM_W - M * 2 - 120 - 236, footerH);
            pictureBox1.SizeMode = PictureBoxSizeMode.Zoom;
            pictureBox1.BackColor = white;
            try { pictureBox1.Image = (Image)resources.GetObject("pictureBox1.Image"); } catch { }

            btnCopiarLog.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnCopiarLog.Location = new Point(FORM_W - M - 222, footerY + 4);
            btnCopiarLog.Size = new Size(222, 46);
            btnCopiarLog.Font = fntSmall;
            btnCopiarLog.ForeColor = coral;
            btnCopiarLog.Text = "Copiar LOG";
            btnCopiarLog.UseVisualStyleBackColor = true;
            btnCopiarLog.Click += btnCopiarLog_Click;

            btnLimparLog.Anchor = AnchorStyles.Bottom | AnchorStyles.Right;
            btnLimparLog.Location = new Point(FORM_W - M - 222, footerY + 4 + 52);
            btnLimparLog.Size = new Size(222, 46);
            btnLimparLog.Font = fntSmall;
            btnLimparLog.ForeColor = coral;
            btnLimparLog.Text = "Limpar LOG";
            btnLimparLog.UseVisualStyleBackColor = true;
            btnLimparLog.Click += btnLimparLog_Click;

            // ── Form ──────────────────────────────────────────────────
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            BackColor = white;
            ClientSize = new Size(FORM_W, footerY + footerH + M);
            FormBorderStyle = FormBorderStyle.FixedToolWindow;
            Text = "MLEGATE - Assinador de REINF";
            ForeColor = SystemColors.ControlText;

            Controls.Add(txtExcel); Controls.Add(btnExcel);
            Controls.Add(txtPfx); Controls.Add(btnPfx);
            Controls.Add(txtOut); Controls.Add(btnOut);
            Controls.Add(textBox2); Controls.Add(cmbAmb);
            Controls.Add(textBox3); Controls.Add(txtAba); Controls.Add(cmbAba);
            Controls.Add(textBox4); Controls.Add(txtPwd);
            Controls.Add(chkAssinarEnviar);

            Controls.Add(btnAjuda);
            Controls.Add(btnGerar);
            Controls.Add(btnEsquecer);
            Controls.Add(textBox1);
            Controls.Add(rtbLog);
            Controls.Add(progressBar1);
            Controls.Add(btnCreditos);
            Controls.Add(pictureBox1);
            Controls.Add(btnCopiarLog);
            Controls.Add(btnLimparLog);

            ((System.ComponentModel.ISupportInitialize)pictureBox1).EndInit();
            ResumeLayout(false);
            PerformLayout();
        }
    }
}