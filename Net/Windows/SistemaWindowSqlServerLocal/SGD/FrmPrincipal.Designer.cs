namespace Office.App
{
    partial class FrmPrincipal
    {
        /// <summary>
        /// Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        /// Clean up any resources being used.
        /// </summary>
        /// <param name="disposing">true if managed resources should be disposed; otherwise, false.</param>
        protected override void Dispose(bool disposing)
        {
            if (disposing && (components != null))
            {
                components.Dispose();
            }
            base.Dispose(disposing);
        }

        #region Windows Form Designer generated code

        /// <summary>
        /// Required method for Designer support - do not modify
        /// the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.backgroundWorker1 = new System.ComponentModel.BackgroundWorker();
            this.LblIncial = new System.Windows.Forms.Label();
            this.dtpFechaInicial = new System.Windows.Forms.DateTimePicker();
            this.dtpFechaFinal = new System.Windows.Forms.DateTimePicker();
            this.label1 = new System.Windows.Forms.Label();
            this.BtnBusca = new System.Windows.Forms.Button();
            this.BtnExportar = new System.Windows.Forms.Button();
            this.dgwRemito = new System.Windows.Forms.DataGridView();
            this.groupBox1 = new System.Windows.Forms.GroupBox();
            this.DtpFechaDespacho = new System.Windows.Forms.DateTimePicker();
            this.BtnEliminaDespacho = new System.Windows.Forms.Button();
            this.label3 = new System.Windows.Forms.Label();
            this.CboEntregaDespacho = new System.Windows.Forms.ComboBox();
            this.label2 = new System.Windows.Forms.Label();
            this.BtnMoverArchivo = new System.Windows.Forms.Button();
            ((System.ComponentModel.ISupportInitialize)(this.dgwRemito)).BeginInit();
            this.groupBox1.SuspendLayout();
            this.SuspendLayout();
            // 
            // LblIncial
            // 
            this.LblIncial.AutoSize = true;
            this.LblIncial.Location = new System.Drawing.Point(31, 49);
            this.LblIncial.Name = "LblIncial";
            this.LblIncial.Size = new System.Drawing.Size(75, 32);
            this.LblIncial.TabIndex = 1;
            this.LblIncial.Text = "Inicial";
            // 
            // dtpFechaInicial
            // 
            this.dtpFechaInicial.Location = new System.Drawing.Point(31, 103);
            this.dtpFechaInicial.Name = "dtpFechaInicial";
            this.dtpFechaInicial.Size = new System.Drawing.Size(337, 39);
            this.dtpFechaInicial.TabIndex = 2;
            // 
            // dtpFechaFinal
            // 
            this.dtpFechaFinal.Location = new System.Drawing.Point(395, 103);
            this.dtpFechaFinal.Name = "dtpFechaFinal";
            this.dtpFechaFinal.Size = new System.Drawing.Size(317, 39);
            this.dtpFechaFinal.TabIndex = 3;
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(395, 49);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(64, 32);
            this.label1.TabIndex = 4;
            this.label1.Text = "Final";
            // 
            // BtnBusca
            // 
            this.BtnBusca.Location = new System.Drawing.Point(774, 84);
            this.BtnBusca.Name = "BtnBusca";
            this.BtnBusca.Size = new System.Drawing.Size(150, 58);
            this.BtnBusca.TabIndex = 5;
            this.BtnBusca.Text = "Buscar";
            this.BtnBusca.UseVisualStyleBackColor = true;
            this.BtnBusca.Click += new System.EventHandler(this.BtnBusca_Click);
            // 
            // BtnExportar
            // 
            this.BtnExportar.Location = new System.Drawing.Point(981, 84);
            this.BtnExportar.Name = "BtnExportar";
            this.BtnExportar.Size = new System.Drawing.Size(150, 58);
            this.BtnExportar.TabIndex = 6;
            this.BtnExportar.Text = "Exportar";
            this.BtnExportar.UseVisualStyleBackColor = true;
            this.BtnExportar.Click += new System.EventHandler(this.BtnExportar_Click);
            // 
            // dgwRemito
            // 
            this.dgwRemito.ColumnHeadersHeightSizeMode = System.Windows.Forms.DataGridViewColumnHeadersHeightSizeMode.AutoSize;
            this.dgwRemito.Location = new System.Drawing.Point(18, 181);
            this.dgwRemito.Name = "dgwRemito";
            this.dgwRemito.RowHeadersWidth = 82;
            this.dgwRemito.RowTemplate.Height = 41;
            this.dgwRemito.Size = new System.Drawing.Size(1609, 753);
            this.dgwRemito.TabIndex = 7;
            this.dgwRemito.RowPrePaint += new System.Windows.Forms.DataGridViewRowPrePaintEventHandler(this.dgwRemito_RowPrePaint);
            // 
            // groupBox1
            // 
            this.groupBox1.Controls.Add(this.DtpFechaDespacho);
            this.groupBox1.Controls.Add(this.BtnEliminaDespacho);
            this.groupBox1.Controls.Add(this.label3);
            this.groupBox1.Controls.Add(this.CboEntregaDespacho);
            this.groupBox1.Controls.Add(this.label2);
            this.groupBox1.Location = new System.Drawing.Point(1454, 3);
            this.groupBox1.Name = "groupBox1";
            this.groupBox1.Size = new System.Drawing.Size(349, 200);
            this.groupBox1.TabIndex = 12;
            this.groupBox1.TabStop = false;
            this.groupBox1.Text = "Despacho";
            // 
            // DtpFechaDespacho
            // 
            this.DtpFechaDespacho.Location = new System.Drawing.Point(129, 38);
            this.DtpFechaDespacho.Name = "DtpFechaDespacho";
            this.DtpFechaDespacho.Size = new System.Drawing.Size(200, 39);
            this.DtpFechaDespacho.TabIndex = 17;
            // 
            // BtnEliminaDespacho
            // 
            this.BtnEliminaDespacho.Location = new System.Drawing.Point(179, 136);
            this.BtnEliminaDespacho.Name = "BtnEliminaDespacho";
            this.BtnEliminaDespacho.Size = new System.Drawing.Size(150, 58);
            this.BtnEliminaDespacho.TabIndex = 16;
            this.BtnEliminaDespacho.Text = "Eliminar";
            this.BtnEliminaDespacho.UseVisualStyleBackColor = true;
            this.BtnEliminaDespacho.Click += new System.EventHandler(this.BtnEliminaDespacho_Click);
            // 
            // label3
            // 
            this.label3.AutoSize = true;
            this.label3.Location = new System.Drawing.Point(16, 91);
            this.label3.Name = "label3";
            this.label3.Size = new System.Drawing.Size(100, 32);
            this.label3.TabIndex = 15;
            this.label3.Text = "Entrega:";
            // 
            // CboEntregaDespacho
            // 
            this.CboEntregaDespacho.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.CboEntregaDespacho.FormattingEnabled = true;
            this.CboEntregaDespacho.Location = new System.Drawing.Point(214, 83);
            this.CboEntregaDespacho.Name = "CboEntregaDespacho";
            this.CboEntregaDespacho.Size = new System.Drawing.Size(115, 40);
            this.CboEntregaDespacho.TabIndex = 14;
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(16, 46);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(81, 32);
            this.label2.TabIndex = 12;
            this.label2.Text = "Fecha:";
            // 
            // BtnMoverArchivo
            // 
            this.BtnMoverArchivo.Location = new System.Drawing.Point(1150, 81);
            this.BtnMoverArchivo.Name = "BtnMoverArchivo";
            this.BtnMoverArchivo.Size = new System.Drawing.Size(227, 58);
            this.BtnMoverArchivo.TabIndex = 13;
            this.BtnMoverArchivo.Text = "Mover Archivos";
            this.BtnMoverArchivo.UseVisualStyleBackColor = true;
            this.BtnMoverArchivo.Click += new System.EventHandler(this.BtnMoverArchivo_Click);
            // 
            // FrmPrincipal
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(13F, 32F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(1815, 934);
            this.Controls.Add(this.BtnMoverArchivo);
            this.Controls.Add(this.groupBox1);
            this.Controls.Add(this.dgwRemito);
            this.Controls.Add(this.BtnExportar);
            this.Controls.Add(this.BtnBusca);
            this.Controls.Add(this.label1);
            this.Controls.Add(this.dtpFechaFinal);
            this.Controls.Add(this.dtpFechaInicial);
            this.Controls.Add(this.LblIncial);
            this.Name = "FrmPrincipal";
            this.Text = "FrmPrincipal";
            this.Load += new System.EventHandler(this.FrmPrincipal_Load);
            ((System.ComponentModel.ISupportInitialize)(this.dgwRemito)).EndInit();
            this.groupBox1.ResumeLayout(false);
            this.groupBox1.PerformLayout();
            this.ResumeLayout(false);
            this.PerformLayout();

        }

        #endregion
        private System.ComponentModel.BackgroundWorker backgroundWorker1;
        private Label LblIncial;
        private DateTimePicker dtpFechaInicial;
        private DateTimePicker dtpFechaFinal;
        private Label label1;
        private Button BtnBusca;
        private Button BtnExportar;
        private DataGridView dgwRemito;
        private GroupBox groupBox1;
        private Label label3;
        private ComboBox CboEntregaDespacho;
        private Label label2;
        private Button BtnEliminaDespacho;
        private DateTimePicker DtpFechaDespacho;
        private Button BtnMoverArchivo;
    }
}