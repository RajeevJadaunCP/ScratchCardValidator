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
    public partial class Upload : Form
    {
        public static DataTable data=new DataTable();
        private FormWindowState previousState = FormWindowState.Normal;
        private bool isMaximized = true;
        private Point lastPoint;

        public Upload(DataTable dt)
        {
            InitializeComponent();
            this.WindowState = FormWindowState.Maximized;
            data = dt;
            List<string> filenames = new List<string>();
            filenames.Add("--All Files--");
            filenames.AddRange(data.AsEnumerable().Select(row => row["Filename"].ToString()).Distinct());
            cb_file.DataSource = filenames;
            cb_file.SelectedIndex = 0;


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
            this.Close();
        }

        private void cb_file_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cb_file.SelectedIndex > 0) 
            {
                string selectedFilename = cb_file.Text.Trim();
                DataView dv = new DataView(data);
                dv.RowFilter = string.Format("Filename = '{0}'", selectedFilename);
                dg_showdata.DataSource = dv;
            }
            else 
            {
                dg_showdata.DataSource = data;
            }
        }
    }
}
