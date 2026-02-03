using ScratchCardValidator.HelperClasses;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ScratchCardValidator.FORMS
{
    public partial class Scanning : Form
    {
        private FormWindowState previousState = FormWindowState.Normal;
        private bool isMaximized = false;
        private Point lastPoint;
        public Scanning()
        {
            InitializeComponent();
        }

        private void pictureBox2_Click(object sender, EventArgs e)
        {
            if (isMaximized)
            {
                previousState = FormWindowState.Normal;
                this.WindowState = FormWindowState.Normal;
                isMaximized = false;
            }
            else
            {
                // Assuming the parent control of pictureBox2 is a Form
                previousState = FormWindowState.Maximized;
                this.WindowState = FormWindowState.Maximized;
                isMaximized = true;
            }
        }

        private void pictureBox3_Click(object sender, EventArgs e)
        {
            this.WindowState = FormWindowState.Minimized;
        }

        private void Form_MouseDown(object sender, MouseEventArgs e)
        {

        }

        private void Form_MouseMove(object sender, MouseEventArgs e)
        {

        }

        private void pictureBox4_Click(object sender, EventArgs e)
        {
            Application.Exit();
        }
    }
}
