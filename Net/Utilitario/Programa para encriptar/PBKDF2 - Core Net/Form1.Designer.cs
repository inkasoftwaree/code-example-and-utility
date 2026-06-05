namespace EncripaDesencripta
{
    partial class Form1
    {
        /// <summary>
        ///  Required designer variable.
        /// </summary>
        private System.ComponentModel.IContainer components = null;

        /// <summary>
        ///  Clean up any resources being used.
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
        ///  Required method for Designer support - do not modify
        ///  the contents of this method with the code editor.
        /// </summary>
        private void InitializeComponent()
        {
            this.label1 = new System.Windows.Forms.Label();
            this.TxtKey = new System.Windows.Forms.TextBox();
            this.label2 = new System.Windows.Forms.Label();
            this.TxtTexto = new System.Windows.Forms.TextBox();
            this.TxtResultado = new System.Windows.Forms.TextBox();
            this.BtnEncripta = new System.Windows.Forms.Button();
            this.BtnDesencripta = new System.Windows.Forms.Button();
            this.BtnSale = new System.Windows.Forms.Button();
            // 
            // label1
            // 
            this.label1.AutoSize = true;
            this.label1.Location = new System.Drawing.Point(141, 13);
            this.label1.Name = "label1";
            this.label1.Size = new System.Drawing.Size(25, 13);
            this.label1.TabIndex = 0;
            this.label1.Text = "Key";
            // 
            // TxtKey
            // 
            this.TxtKey.Font = new System.Drawing.Font("Tahoma", 11F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point);
            this.TxtKey.Location = new System.Drawing.Point(172, 13);
            this.TxtKey.Name = "TxtKey";
            this.TxtKey.Size = new System.Drawing.Size(541, 25);
            //this.TxtKey.Anchor = System.Windows.Forms.AnchorStyles.Right;
            //this.TxtKey.Dock = System.Windows.Forms.DockStyle.Right;
            this.TxtKey.TabIndex = 1;           
            // 
            // label2
            // 
            this.label2.AutoSize = true;
            this.label2.Location = new System.Drawing.Point(8, 59);
            this.label2.Name = "label2";
            this.label2.Size = new System.Drawing.Size(158, 13);
            this.label2.TabIndex = 2;
            this.label2.Text = "Texto a encriptar/desencriptar:";
            // 
            // TxtTexto
            // 
            this.TxtTexto.Font = new System.Drawing.Font("Tahoma", 11F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point);
            this.TxtTexto.Location = new System.Drawing.Point(172, 59);
            this.TxtTexto.Name = "TxtTexto";
            this.TxtTexto.Size = new System.Drawing.Size(541, 25);
         
            this.TxtTexto.TabIndex = 3;
            // 
            // TxtResultado
            // 
            this.TxtResultado.BackColor = System.Drawing.Color.FromArgb(((int)(((byte)(224)))), ((int)(((byte)(224)))), ((int)(((byte)(224)))));
            this.TxtResultado.Font = new System.Drawing.Font("Tahoma", 11F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point);
            this.TxtResultado.ForeColor = System.Drawing.Color.Black;
            this.TxtResultado.Location = new System.Drawing.Point(172, 99);
            this.TxtResultado.Name = "TxtResultado";
            this.TxtResultado.ReadOnly = true;
            this.TxtResultado.Size = new System.Drawing.Size(541, 25);
          
            this.TxtResultado.TabIndex = 4;
            // 
            // BtnEncripta
            // 
            this.BtnEncripta.Location = new System.Drawing.Point(232, 145);
            this.BtnEncripta.Name = "BtnEncripta";
            this.BtnEncripta.Size = new System.Drawing.Size(75, 23);
            this.BtnEncripta.TabIndex = 5;
            this.BtnEncripta.Text = "Encriptar";
            this.BtnEncripta.UseVisualStyleBackColor = true;
            this.BtnEncripta.Click += new System.EventHandler(this.BtnEncripta_Click);
            // 
            // BtnDesencripta
            // 
            this.BtnDesencripta.Location = new System.Drawing.Point(335, 145);
            this.BtnDesencripta.Name = "BtnDesencripta";
            this.BtnDesencripta.Size = new System.Drawing.Size(75, 23);
            this.BtnDesencripta.TabIndex = 6;
            this.BtnDesencripta.Text = "Desencripta";
            this.BtnDesencripta.UseVisualStyleBackColor = true;
            this.BtnDesencripta.Click += new System.EventHandler(this.BtnDesencripta_Click);
            // 
            // BtnSale
            // 
            this.BtnSale.Location = new System.Drawing.Point(438, 145);
            this.BtnSale.Name = "BtnSale";
            this.BtnSale.Size = new System.Drawing.Size(75, 23);
            this.BtnSale.TabIndex = 7;
            this.BtnSale.Text = "Salir";
            this.BtnSale.UseVisualStyleBackColor = true;
            this.BtnSale.Click += new System.EventHandler(this.BtnSale_Click);
            // 
            // Form1
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.ClientSize = new System.Drawing.Size(719, 183);

            this.AutoSize = true;
            this.AutoSizeMode = System.Windows.Forms.AutoSizeMode.GrowAndShrink;

            this.Controls.Add(this.BtnSale);
            this.Controls.Add(this.BtnDesencripta);
            this.Controls.Add(this.BtnEncripta);
            this.Controls.Add(this.TxtResultado);
            this.Controls.Add(this.TxtTexto);
            this.Controls.Add(this.label2);
            this.Controls.Add(this.TxtKey);
            this.Controls.Add(this.label1);
            this.Name = "Form1";
            this.Text = "Encriptar - Desencriptar";

        }

        #endregion

        private System.Windows.Forms.Label label1;
        private System.Windows.Forms.TextBox TxtKey;
        private System.Windows.Forms.Label label2;
        private System.Windows.Forms.TextBox TxtTexto;
        private System.Windows.Forms.TextBox TxtResultado;
        private System.Windows.Forms.Button BtnEncripta;
        private System.Windows.Forms.Button BtnDesencripta;
        private System.Windows.Forms.Button BtnSale;
    }
}

