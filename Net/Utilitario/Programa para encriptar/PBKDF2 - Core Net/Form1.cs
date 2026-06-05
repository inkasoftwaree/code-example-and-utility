using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace EncripaDesencripta
{
    public partial class Form1 : Form
    {
        public Form1()
        {
            InitializeComponent();
        }

        private void BtnEncripta_Click(object sender, EventArgs e)
        {
            TxtResultado.Text  = StringCipher.Encrypt(TxtTexto.Text, TxtKey.Text);
        }

        private void BtnDesencripta_Click(object sender, EventArgs e)
        {
            TxtResultado.Text = StringCipher.Decrypt(TxtTexto.Text, TxtKey.Text);
        }

        private void BtnSale_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }

    }
}
