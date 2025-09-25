using System;
using System.Windows.Forms;

namespace REINFSignerPedroV2
{
    partial class Form1
    {
        private System.ComponentModel.IContainer _components = null;

        private TextBox txtExcel;
        private Button btnExcel;
        private TextBox txtAba;
        private TextBox txtOut;
        private Button btnOut;
        private CheckBox chkAssinarEnviar;
        private TextBox txtPfx;
        private Button btnPfx;
        private TextBox txtPwd;
        private ComboBox cmbAmb;
        private Button btnGerar;
        private Button btnConsultar;
        private RichTextBox rtbLog;

        protected override void Dispose(bool disposing)
        {
            if (disposing && (_components != null)) _components.Dispose();
            base.Dispose(disposing);
        }

        private void InitializeComponent()
        {
            System.ComponentModel.ComponentResourceManager resources = new System.ComponentModel.ComponentResourceManager(typeof(Form1));
            txtExcel = new TextBox();
            btnExcel = new Button();
            txtAba = new TextBox();
            txtOut = new TextBox();
            btnOut = new Button();
            chkAssinarEnviar = new CheckBox();
            txtPfx = new TextBox();
            btnPfx = new Button();
            txtPwd = new TextBox();
            cmbAmb = new ComboBox();
            btnGerar = new Button();
            btnConsultar = new Button();
            rtbLog = new RichTextBox();
            pictureBox1 = new PictureBox();
            btnCopiarLog = new Button();
            btnLimparLog = new Button();
            textBox1 = new TextBox();
            textBox3 = new TextBox();
            textBox2 = new TextBox();
            textBox4 = new TextBox();
            btnAjuda = new Button();
            ((System.ComponentModel.ISupportInitialize)pictureBox1).BeginInit();
            SuspendLayout();
            // 
            // txtExcel
            // 
            txtExcel.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            txtExcel.BackColor = Color.FromArgb(255, 128, 0);
            txtExcel.Location = new Point(12, 12);
            txtExcel.Name = "txtExcel";
            txtExcel.Size = new Size(1189, 27);
            txtExcel.TabIndex = 0;
            txtExcel.Text = "Caminho da Planilha";
            // 
            // btnExcel
            // 
            btnExcel.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnExcel.Location = new Point(1207, 12);
            btnExcel.Name = "btnExcel";
            btnExcel.Size = new Size(90, 27);
            btnExcel.TabIndex = 1;
            btnExcel.Text = "Planilha…";
            btnExcel.Click += btnExcel_Click;
            // 
            // txtAba
            // 
            txtAba.BackColor = SystemColors.HighlightText;
            txtAba.Font = new Font("Segoe UI", 10.8F, FontStyle.Bold, GraphicsUnit.Point, 0);
            txtAba.Location = new Point(118, 174);
            txtAba.Name = "txtAba";
            txtAba.PlaceholderText = "Nome da aba (ex: R4010)";
            txtAba.Size = new Size(798, 31);
            txtAba.TabIndex = 2;
            txtAba.Text = "R4010";
            txtAba.TextChanged += txtAba_TextChanged;
            // 
            // txtOut
            // 
            txtOut.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            txtOut.BackColor = Color.FromArgb(255, 128, 0);
            txtOut.Location = new Point(12, 96);
            txtOut.Name = "txtOut";
            txtOut.Size = new Size(1189, 27);
            txtOut.TabIndex = 3;
            // 
            // btnOut
            // 
            btnOut.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnOut.Location = new Point(1207, 96);
            btnOut.Name = "btnOut";
            btnOut.Size = new Size(90, 27);
            btnOut.TabIndex = 4;
            btnOut.Text = "Saída…";
            btnOut.Click += btnOut_Click;
            // 
            // chkAssinarEnviar
            // 
            chkAssinarEnviar.BackColor = Color.White;
            chkAssinarEnviar.Checked = true;
            chkAssinarEnviar.CheckState = CheckState.Checked;
            chkAssinarEnviar.Font = new Font("Segoe UI Semibold", 10F, FontStyle.Bold);
            chkAssinarEnviar.Location = new Point(312, 217);
            chkAssinarEnviar.Name = "chkAssinarEnviar";
            chkAssinarEnviar.Size = new Size(158, 34);
            chkAssinarEnviar.TabIndex = 5;
            chkAssinarEnviar.Text = "Assinar e Enviar";
            chkAssinarEnviar.UseVisualStyleBackColor = false;
            // 
            // txtPfx
            // 
            txtPfx.Anchor = AnchorStyles.Top | AnchorStyles.Left | AnchorStyles.Right;
            txtPfx.BackColor = Color.FromArgb(255, 128, 0);
            txtPfx.Location = new Point(12, 54);
            txtPfx.Name = "txtPfx";
            txtPfx.PlaceholderText = "Caminho do .pfx";
            txtPfx.Size = new Size(1189, 27);
            txtPfx.TabIndex = 6;
            txtPfx.Text = "Caminho do .pfx";
            // 
            // btnPfx
            // 
            btnPfx.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnPfx.Location = new Point(1207, 54);
            btnPfx.Name = "btnPfx";
            btnPfx.Size = new Size(90, 28);
            btnPfx.TabIndex = 7;
            btnPfx.Text = "Pfx...";
            btnPfx.Click += btnPfx_Click;
            // 
            // txtPwd
            // 
            txtPwd.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            txtPwd.BackColor = Color.FromArgb(255, 128, 0);
            txtPwd.Font = new Font("Segoe UI", 10.8F, FontStyle.Bold);
            txtPwd.Location = new Point(118, 217);
            txtPwd.Name = "txtPwd";
            txtPwd.PlaceholderText = "Senha";
            txtPwd.Size = new Size(178, 31);
            txtPwd.TabIndex = 8;
            txtPwd.UseSystemPasswordChar = true;
            // 
            // cmbAmb
            // 
            cmbAmb.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            cmbAmb.BackColor = Color.FromArgb(255, 128, 0);
            cmbAmb.DropDownStyle = ComboBoxStyle.DropDownList;
            cmbAmb.Font = new Font("Segoe UI", 10.8F);
            cmbAmb.Location = new Point(118, 132);
            cmbAmb.Name = "cmbAmb";
            cmbAmb.Size = new Size(798, 33);
            cmbAmb.TabIndex = 9;
            // 
            // btnGerar
            // 
            btnGerar.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnGerar.BackColor = Color.White;
            btnGerar.Font = new Font("Segoe UI", 13.8F, FontStyle.Bold, GraphicsUnit.Point, 0);
            btnGerar.ForeColor = Color.Coral;
            btnGerar.Location = new Point(922, 132);
            btnGerar.Name = "btnGerar";
            btnGerar.Size = new Size(375, 124);
            btnGerar.TabIndex = 11;
            btnGerar.Text = "1. Gerar Assinatura";
            btnGerar.UseVisualStyleBackColor = false;
            btnGerar.Click += btnGerar_Click;
            // 
            // btnConsultar
            // 
            btnConsultar.Anchor = AnchorStyles.Top | AnchorStyles.Right;
            btnConsultar.Font = new Font("Segoe UI Semibold", 10.8F, FontStyle.Bold, GraphicsUnit.Point, 0);
            btnConsultar.ForeColor = Color.Coral;
            btnConsultar.Location = new Point(470, 211);
            btnConsultar.Name = "btnConsultar";
            btnConsultar.Size = new Size(446, 45);
            btnConsultar.TabIndex = 10;
            btnConsultar.Text = "2. Consultar Operação de Assinatura";
            btnConsultar.Click += btnConsultar_Click;
            // 
            // rtbLog
            // 
            rtbLog.Anchor = AnchorStyles.Top | AnchorStyles.Bottom | AnchorStyles.Left | AnchorStyles.Right;
            rtbLog.BackColor = Color.Silver;
            rtbLog.Font = new Font("Segoe UI", 10.2F, FontStyle.Bold, GraphicsUnit.Point, 0);
            rtbLog.Location = new Point(12, 262);
            rtbLog.Name = "rtbLog";
            rtbLog.ReadOnly = true;
            rtbLog.Size = new Size(1285, 345);
            rtbLog.TabIndex = 12;
            rtbLog.Text = "";
            // 
            // pictureBox1
            // 
            pictureBox1.BackgroundImageLayout = ImageLayout.None;
            pictureBox1.Cursor = Cursors.No;
            pictureBox1.Image = (Image)resources.GetObject("pictureBox1.Image");
            pictureBox1.Location = new Point(12, 613);
            pictureBox1.Name = "pictureBox1";
            pictureBox1.Size = new Size(1285, 108);
            pictureBox1.SizeMode = PictureBoxSizeMode.Zoom;
            pictureBox1.TabIndex = 13;
            pictureBox1.TabStop = false;
            // 
            // btnCopiarLog
            // 
            btnCopiarLog.BackColor = Color.White;
            btnCopiarLog.Font = new Font("Segoe UI Semibold", 9F, FontStyle.Bold | FontStyle.Italic, GraphicsUnit.Point, 0);
            btnCopiarLog.ForeColor = Color.Coral;
            btnCopiarLog.Location = new Point(1075, 617);
            btnCopiarLog.Name = "btnCopiarLog";
            btnCopiarLog.Size = new Size(222, 47);
            btnCopiarLog.TabIndex = 14;
            btnCopiarLog.Text = "Copiar LOG";
            btnCopiarLog.UseVisualStyleBackColor = false;
            btnCopiarLog.Click += btnCopiarLog_Click;
            // 
            // btnLimparLog
            // 
            btnLimparLog.Font = new Font("Segoe UI Semibold", 9F, FontStyle.Bold | FontStyle.Italic, GraphicsUnit.Point, 0);
            btnLimparLog.ForeColor = Color.Coral;
            btnLimparLog.Location = new Point(1075, 667);
            btnLimparLog.Name = "btnLimparLog";
            btnLimparLog.Size = new Size(222, 47);
            btnLimparLog.TabIndex = 15;
            btnLimparLog.Text = "Limpar LOG";
            btnLimparLog.UseVisualStyleBackColor = true;
            btnLimparLog.Click += btnLimparLog_Click;
            // 
            // textBox1
            // 
            textBox1.BackColor = Color.White;
            textBox1.BorderStyle = BorderStyle.None;
            textBox1.Font = new Font("Segoe UI", 8F);
            textBox1.ForeColor = Color.FromArgb(255, 128, 0);
            textBox1.Location = new Point(12, 703);
            textBox1.Name = "textBox1";
            textBox1.Size = new Size(408, 18);
            textBox1.TabIndex = 16;
            textBox1.Text = "Desenvolvido por Pedro Cavariani | Felipe Ferreira - 2025";
            // 
            // textBox3
            // 
            textBox3.BackColor = Color.White;
            textBox3.BorderStyle = BorderStyle.None;
            textBox3.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
            textBox3.ForeColor = Color.FromArgb(255, 128, 0);
            textBox3.Location = new Point(12, 174);
            textBox3.Name = "textBox3";
            textBox3.Size = new Size(100, 25);
            textBox3.TabIndex = 17;
            textBox3.Text = "Evento:";
            // 
            // textBox2
            // 
            textBox2.BackColor = Color.White;
            textBox2.BorderStyle = BorderStyle.None;
            textBox2.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
            textBox2.ForeColor = Color.FromArgb(255, 128, 0);
            textBox2.Location = new Point(12, 132);
            textBox2.Name = "textBox2";
            textBox2.Size = new Size(100, 25);
            textBox2.TabIndex = 18;
            textBox2.Text = "Ambiente:";
            // 
            // textBox4
            // 
            textBox4.BackColor = Color.White;
            textBox4.BorderStyle = BorderStyle.None;
            textBox4.Font = new Font("Segoe UI", 11F, FontStyle.Bold);
            textBox4.ForeColor = Color.FromArgb(255, 128, 0);
            textBox4.Location = new Point(12, 220);
            textBox4.Name = "textBox4";
            textBox4.Size = new Size(66, 25);
            textBox4.TabIndex = 19;
            textBox4.Text = "Senha:";
            // 
            // btnAjuda
            // 
            btnAjuda.Font = new Font("Segoe UI", 9F, FontStyle.Bold, GraphicsUnit.Point, 0);
            btnAjuda.ForeColor = Color.MediumSlateBlue;
            btnAjuda.Location = new Point(896, 617);
            btnAjuda.Name = "btnAjuda";
            btnAjuda.Size = new Size(173, 97);
            btnAjuda.TabIndex = 21;
            btnAjuda.Text = "Ajuda / Como Utilizar";
            btnAjuda.UseMnemonic = false;
            btnAjuda.UseVisualStyleBackColor = true;
            btnAjuda.Click += btnAjuda_Click;
            // 
            // Form1
            // 
            AutoScaleDimensions = new SizeF(8F, 20F);
            AutoScaleMode = AutoScaleMode.Font;
            BackColor = Color.White;
            ClientSize = new Size(1309, 726);
            Controls.Add(btnAjuda);
            Controls.Add(textBox4);
            Controls.Add(textBox2);
            Controls.Add(textBox3);
            Controls.Add(textBox1);
            Controls.Add(btnLimparLog);
            Controls.Add(btnCopiarLog);
            Controls.Add(pictureBox1);
            Controls.Add(txtExcel);
            Controls.Add(btnExcel);
            Controls.Add(txtAba);
            Controls.Add(txtOut);
            Controls.Add(btnOut);
            Controls.Add(chkAssinarEnviar);
            Controls.Add(txtPfx);
            Controls.Add(btnPfx);
            Controls.Add(txtPwd);
            Controls.Add(cmbAmb);
            Controls.Add(btnConsultar);
            Controls.Add(btnGerar);
            Controls.Add(rtbLog);
            ForeColor = SystemColors.ControlText;
            FormBorderStyle = FormBorderStyle.FixedToolWindow;
            Name = "Form1";
            Text = "MLEGATE - Assinador de REINF";
            ((System.ComponentModel.ISupportInitialize)pictureBox1).EndInit();
            ResumeLayout(false);
            PerformLayout();
        }
        private PictureBox pictureBox1;
        private Button btnCopiarLog;
        private Button btnLimparLog;
        private TextBox textBox1;
        private TextBox textBox3;
        private TextBox textBox2;
        private TextBox textBox4;
        private Button btnAjuda;
    }
}
