using ScratchCardValidator.HelperClasses;
using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Data;
using System.Drawing;
using System.Linq;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;

namespace ScratchCardValidator.FORMS
{
    public partial class AddCustomer : Form
    {
        public AddCustomer()
        {
            InitializeComponent();
        }


        private void roundButton1_Click(object sender, EventArgs e)
        {
            this.Close();
        }

        private void AddCustomer_Load(object sender, EventArgs e)
        {
            cb_product.SelectedIndex= 0;
        }

        private void btnupload_Click(object sender, EventArgs e)
        {
            try
            {
                if (string.IsNullOrEmpty(txt_icicid.Text))
                {
                    MessageBox.Show("Please Enter the valid Customer name.");
                }
                else
                {
                    if(Database.CheckCustomer(txt_icicid.Text, cb_product.Text.Trim()))
                    {
                        MessageBox.Show("Already existed customer with this product name.");
                    }
                    else
                    {
                        Database.AddCustomer(txt_icicid.Text, cb_product.Text.Trim());
                        MessageBox.Show("Customer Created Sucessfully");
                        this.DialogResult = DialogResult.OK;
                        this.Close();
                    }
                    
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                Log.Msg($"Error while customer creation : "+ex.Message);
            }
            
        }
    }
}
