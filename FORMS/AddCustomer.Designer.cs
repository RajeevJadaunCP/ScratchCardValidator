namespace ScratchCardValidator.FORMS
{
    partial class AddCustomer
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
            this.groupBox4 = new System.Windows.Forms.GroupBox();
            this.cb_product = new System.Windows.Forms.ComboBox();
            this.label7 = new System.Windows.Forms.Label();
            this.label8 = new System.Windows.Forms.Label();
            this.txt_icicid = new System.Windows.Forms.TextBox();
            this.btnupload = new ScratchCardValidator.HelperClasses.RoundButton();
            this.roundButton1 = new ScratchCardValidator.HelperClasses.RoundButton();
            this.groupBox4.SuspendLayout();
            this.SuspendLayout();
            // 
            // groupBox4
            // 
            this.groupBox4.Anchor = ((System.Windows.Forms.AnchorStyles)(((System.Windows.Forms.AnchorStyles.Top | System.Windows.Forms.AnchorStyles.Left) 
            | System.Windows.Forms.AnchorStyles.Right)));
            this.groupBox4.Controls.Add(this.roundButton1);
            this.groupBox4.Controls.Add(this.btnupload);
            this.groupBox4.Controls.Add(this.txt_icicid);
            this.groupBox4.Controls.Add(this.cb_product);
            this.groupBox4.Controls.Add(this.label7);
            this.groupBox4.Controls.Add(this.label8);
            this.groupBox4.Font = new System.Drawing.Font("Segoe UI Semibold", 12F, System.Drawing.FontStyle.Bold, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.groupBox4.Location = new System.Drawing.Point(32, 33);
            this.groupBox4.Name = "groupBox4";
            this.groupBox4.Size = new System.Drawing.Size(577, 359);
            this.groupBox4.TabIndex = 5;
            this.groupBox4.TabStop = false;
            this.groupBox4.Text = "Create Customer";
            // 
            // cb_product
            // 
            this.cb_product.DropDownStyle = System.Windows.Forms.ComboBoxStyle.DropDownList;
            this.cb_product.Font = new System.Drawing.Font("Arial Rounded MT Bold", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.cb_product.FormattingEnabled = true;
            this.cb_product.Items.AddRange(new object[] {
            "WBIOT",
            "Normal"});
            this.cb_product.Location = new System.Drawing.Point(249, 121);
            this.cb_product.Name = "cb_product";
            this.cb_product.Size = new System.Drawing.Size(237, 26);
            this.cb_product.TabIndex = 35;
            // 
            // label7
            // 
            this.label7.AutoSize = true;
            this.label7.Font = new System.Drawing.Font("Arial Rounded MT Bold", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label7.Location = new System.Drawing.Point(107, 124);
            this.label7.Name = "label7";
            this.label7.Size = new System.Drawing.Size(136, 18);
            this.label7.TabIndex = 29;
            this.label7.Text = "Select Product :";
            // 
            // label8
            // 
            this.label8.AutoSize = true;
            this.label8.Font = new System.Drawing.Font("Arial Rounded MT Bold", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.label8.Location = new System.Drawing.Point(50, 81);
            this.label8.Name = "label8";
            this.label8.Size = new System.Drawing.Size(193, 18);
            this.label8.TabIndex = 28;
            this.label8.Text = "Enter Customer Name :";
            // 
            // txt_icicid
            // 
            this.txt_icicid.BorderStyle = System.Windows.Forms.BorderStyle.FixedSingle;
            this.txt_icicid.Font = new System.Drawing.Font("Arial Rounded MT Bold", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.txt_icicid.Location = new System.Drawing.Point(249, 79);
            this.txt_icicid.Name = "txt_icicid";
            this.txt_icicid.Size = new System.Drawing.Size(237, 26);
            this.txt_icicid.TabIndex = 37;
            // 
            // btnupload
            // 
            this.btnupload.BorderColor = System.Drawing.Color.DodgerBlue;
            this.btnupload.ButtonColor = System.Drawing.Color.DodgerBlue;
            this.btnupload.Cursor = System.Windows.Forms.Cursors.Arrow;
            this.btnupload.FlatAppearance.BorderSize = 0;
            this.btnupload.FlatAppearance.MouseDownBackColor = System.Drawing.SystemColors.Control;
            this.btnupload.FlatAppearance.MouseOverBackColor = System.Drawing.SystemColors.Control;
            this.btnupload.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.btnupload.Font = new System.Drawing.Font("Arial Rounded MT Bold", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.btnupload.Location = new System.Drawing.Point(205, 195);
            this.btnupload.Name = "btnupload";
            this.btnupload.OnHoverBorderColor = System.Drawing.Color.DodgerBlue;
            this.btnupload.OnHoverButtonColor = System.Drawing.Color.White;
            this.btnupload.OnHoverTextColor = System.Drawing.Color.DodgerBlue;
            this.btnupload.Size = new System.Drawing.Size(180, 33);
            this.btnupload.TabIndex = 38;
            this.btnupload.Text = "Create Customer";
            this.btnupload.TextColor = System.Drawing.Color.White;
            this.btnupload.UseVisualStyleBackColor = true;
            this.btnupload.Click += new System.EventHandler(this.btnupload_Click);
            // 
            // roundButton1
            // 
            this.roundButton1.BorderColor = System.Drawing.Color.Red;
            this.roundButton1.ButtonColor = System.Drawing.Color.Red;
            this.roundButton1.Cursor = System.Windows.Forms.Cursors.Arrow;
            this.roundButton1.FlatAppearance.BorderSize = 0;
            this.roundButton1.FlatAppearance.MouseDownBackColor = System.Drawing.SystemColors.Control;
            this.roundButton1.FlatAppearance.MouseOverBackColor = System.Drawing.SystemColors.Control;
            this.roundButton1.FlatStyle = System.Windows.Forms.FlatStyle.Flat;
            this.roundButton1.Font = new System.Drawing.Font("Arial Rounded MT Bold", 12F, System.Drawing.FontStyle.Regular, System.Drawing.GraphicsUnit.Point, ((byte)(0)));
            this.roundButton1.Location = new System.Drawing.Point(227, 243);
            this.roundButton1.Name = "roundButton1";
            this.roundButton1.OnHoverBorderColor = System.Drawing.Color.Red;
            this.roundButton1.OnHoverButtonColor = System.Drawing.Color.White;
            this.roundButton1.OnHoverTextColor = System.Drawing.Color.Red;
            this.roundButton1.Size = new System.Drawing.Size(127, 33);
            this.roundButton1.TabIndex = 39;
            this.roundButton1.Text = "Cancel";
            this.roundButton1.TextColor = System.Drawing.Color.White;
            this.roundButton1.UseVisualStyleBackColor = true;
            this.roundButton1.Click += new System.EventHandler(this.roundButton1_Click);
            // 
            // AddCustomer
            // 
            this.AutoScaleDimensions = new System.Drawing.SizeF(6F, 13F);
            this.AutoScaleMode = System.Windows.Forms.AutoScaleMode.Font;
            this.BackgroundImage = global::ScratchCardValidator.Properties.Resources._17545;
            this.ClientSize = new System.Drawing.Size(632, 416);
            this.Controls.Add(this.groupBox4);
            this.FormBorderStyle = System.Windows.Forms.FormBorderStyle.None;
            this.Name = "AddCustomer";
            this.StartPosition = System.Windows.Forms.FormStartPosition.CenterScreen;
            this.Text = "AddCustomer";
            this.Load += new System.EventHandler(this.AddCustomer_Load);
            this.groupBox4.ResumeLayout(false);
            this.groupBox4.PerformLayout();
            this.ResumeLayout(false);

        }

        #endregion

        private System.Windows.Forms.GroupBox groupBox4;
        private System.Windows.Forms.ComboBox cb_product;
        private System.Windows.Forms.Label label7;
        private System.Windows.Forms.Label label8;
        private System.Windows.Forms.TextBox txt_icicid;
        private HelperClasses.RoundButton btnupload;
        private HelperClasses.RoundButton roundButton1;
    }
}