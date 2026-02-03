using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using PasswordManager;
using ScratchCardValidator.HelperClasses;
using static System.Windows.Forms.VisualStyles.VisualStyleElement.StartPanel;
using static ScratchCardValidator.HelperClasses.Database;
namespace ScratchCardValidator.FORMS
{
    public partial class Login : Form
    {
        private FormWindowState previousState = FormWindowState.Normal;
        private bool isMaximized = false;
        private Point lastPoint;
		private int failedAttempts = 0;
		private int maxAttempts = 5;

		public Login()
        {
            InitializeComponent();
            this.DoubleBuffered = true;
            Log.Msg("Scartch Card Tool is running...");
			if (Debugger.IsAttached)
			{
				txtUsername.Text = "CPadmin1123";
				//txtPassword.Text = "Admin1234@colorplast";
				txtPassword.Text = "Admin@123456789";
			}
			else
			{
				txtUsername.Text = Environment.UserName;
				txtUsername.Enabled = false;
			}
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
            if (e.Button == MouseButtons.Left)
            {
                lastPoint = new Point(e.X, e.Y);
            }
        }

        private void Form_MouseMove(object sender, MouseEventArgs e)
        {
            if (e.Button == MouseButtons.Left)
            {
                this.Left += e.X - lastPoint.X;
                this.Top += e.Y - lastPoint.Y;
            }
        }

        private void pictureBox4_Click(object sender, EventArgs e)
        {
            Log.Msg($"User has logged out of the system.");
            Application.Exit();
        }


        private void btnlogin_Click(object sender, EventArgs e)
        {
			string username = txtUsername.Text;
			string password = txtPassword.Text;

			if (string.IsNullOrEmpty(username))
			{
				MessageBox.Show("Please Enter Username.", "Warning");
			}
			else
			{
				if (string.IsNullOrEmpty(password))
				{
					MessageBox.Show("Please Enter Password.", "Warning");
				}
				else
				{
					try
					{
						LoginMaster user = Database.GetUser(username);
						if (user.Username != null)
						{
							if (user.IsActive == 1)
							{
								if (password.Trim() == user.Password)
								{
									Log.Msg($"User '{username}' has logged into the system.");
									this.Hide();
									Dashboard dash = new Dashboard(username, user.RoleID);
									if (previousState == FormWindowState.Maximized)
										dash.WindowState = FormWindowState.Maximized;
									else if (previousState == FormWindowState.Minimized)
										dash.WindowState = FormWindowState.Minimized;
									dash.ShowDialog();
								}
								else
								{
									MessageBox.Show($"Password is Incorrect!", "Warning");
								}
							}
							else
							{
								MessageBox.Show("Your Account is locked. Please contact the administrator.", "Warning");
                                Log.Msg($"User Account({username}) is locked. Please contact the administrator.");
                            }
						}
						else
						{
							MessageBox.Show("Invalid Username.", "Warning");
                           
                        }
					}
					catch(Exception ex)
					{
						MessageBox.Show(ex.Message, "Error");
                        Log.Msg($"Error while login : " + ex.Message);
                    }

				}
			}
		}
	}
}
