using ClosedXML.Excel;
using DocumentFormat.OpenXml.Bibliography;
using Irony;
//using DocumentFormat.OpenXml.Drawing.Charts;
//using DocumentFormat.OpenXml.Drawing.Diagrams;
//using DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using ScratchCardValidator.HelperClasses;
using System;
using System.Collections;
using System.Collections.Generic;
using System.ComponentModel;
using System.Configuration;
using System.Data;
using System.Data.Common;
using System.Data.OleDb;
using System.Data.SqlClient;
using System.Diagnostics;
using System.Drawing;
using System.IO;
using System.IO.Ports;
using System.Linq;
using System.Reflection.Emit;
using System.Runtime.Remoting.Messaging;
using System.Security.Cryptography;
using System.Text;
using System.Threading.Tasks;
using System.Windows.Forms;
using static System.Net.WebRequestMethods;
using static System.Windows.Forms.VisualStyles.VisualStyleElement;


/*
 * 26092025 : RAjeev Jadaun mSc checking is rmoved om inner label scanning as per production error reporting as cp RJIl data hasve msc in inner lanbel data
 */
namespace ScratchCardValidator.FORMS
{
    public partial class Dashboard : Form
    {
        //public static string connectionString = EncryptionDecryption.DecryptString(ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString, "XCgMNAvzSA3q+OkIEDf+8Q==");
        public static string ConString = ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString;
        private FormWindowState previousState = FormWindowState.Normal;
        private bool isMaximized = false;
        private System.Drawing.Point lastPoint;
        private static string directoryPath = "", selectedfile = "", selectedPO = "", scanned_labels="";
        public static string username = "", pending_scanned_data = "";
        public static int role = 0, innerQty = 0,  outerQty=0, palletQty = 0,Reel_Qty=0;

        HashSet<string> pendingSet = new HashSet<string>();
        HashSet<string> scannedSet = new HashSet<string>();
        List<string> scannedList = new List<string>();
        List<string> innerlabellist = new List<string>();
        List<string> inner_label_list_all = new List<string>();
        
        public Dashboard(string user,int r)
        {


            InitializeComponent();
            //richTextBox3.Visible  = false;
            username = user;
            role = r;
            this.DoubleBuffered = true;
            Log.Msg($"'{username}' moved on Upload Tab.");
            
            comboCustomer.Items.Clear();
            comboProduct.Items.Clear();
            //LoadCustomers();

            LoadCustomers_generic();

            ComboBinder.LoadCustomerProductFile(comboCustomer, comboProduct, cb_File);

            // Hide a specific tab
            TabPage tabToHide = das_tab_control.TabPages["Scan"]; // use the TabPage name or index
            das_tab_control.TabPages.Remove(tabToHide);
        }


        private void LoadCustomers_generic()
        {
            var dt = ComboBoxService.GetCustomers();
            ComboBoxHelper.BindComboBox(cbxCustomer, dt, "Customer", "--Select Customer--");
        }
        private void cbxCustomer_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbxCustomer.SelectedIndex <= 0)
                return;

            string customer = cbxCustomer.Text;

            var dt = ComboBoxService.GetProducts(customer);
            ComboBoxHelper.BindComboBox(cbxProduct, dt, "Product", "--Select Product--");

            cb_report_file.DataSource = null; // reset file combo
        }


        private void cbxProduct_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (cbxProduct.SelectedIndex <= 0)
                return;

            string customer = cbxCustomer.Text;
            string product = cbxProduct.Text;

            var dt = ComboBoxService.GetFiles(customer, product);
            ComboBoxHelper.BindComboBox(cb_report_file, dt, "File_Name", "--Select File--");

            // Clear existing items
            cb_repo.Items.Clear();
            cb_repo.Items.Add("--Please Select--");

            DataTable dt1 = GetCustomerProductData(customer, product);

            if (dt1.Rows.Count > 0)
            {
                DataRow row = dt1.Rows[0];

                bool IsValidQty(object value)
                {
                    return value != DBNull.Value && Convert.ToDecimal(value) > 0;
                }
                if (IsValidQty(row["Reel_Qty"]) && IsValidQty(row["Inner_Box_Qty"]))
                    cb_repo.Items.Add("Inner VS Card");
                if (IsValidQty(row["Inner_Box_Qty"]) && IsValidQty(row["Outer_Box_Qty"]))
                    cb_repo.Items.Add("Outter VS Inner");
                if (IsValidQty(row["Pallet_Box_Qty"]) && IsValidQty(row["Outer_Box_Qty"]))
                    cb_repo.Items.Add("Pellet VS Outter");

            }
            cb_repo.SelectedIndex = 0;
        }






        private void comboCustomer_SelectedIndexChanged(object sender, EventArgs e)
        {
            LoadProducts();
        }
        private void LoadCustomers()
        {
            string query = "SELECT DISTINCT Customer FROM ScratchCard_Scanning_cust_master";

            using (SqlConnection con = new SqlConnection(ConString))
            {
                SqlDataAdapter da = new SqlDataAdapter(query, con);
                DataTable dt = new DataTable();
                da.Fill(dt);
                // Add default row
                DataRow dr = dt.NewRow();
                dr["Customer"] = "--Please Select--";
                dt.Rows.InsertAt(dr, 0);
                comboCustomer.DataSource = dt;
                comboCustomer.DisplayMember = "Customer";
            }
        }

        private void LoadProducts()
        {
            string query = "SELECT DISTINCT Product FROM ScratchCard_Scanning_cust_master WHERE Customer=@cust";

            using (SqlConnection con = new SqlConnection(ConString))
            {
                SqlCommand cmd = new SqlCommand(query, con);
                cmd.Parameters.AddWithValue("@cust", comboCustomer.Text);

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                DataTable dt = new DataTable();
                da.Fill(dt);
                // Add default row
                DataRow dr = dt.NewRow();
                dr["Product"] = "--Please Select--";
                dt.Rows.InsertAt(dr, 0);
                comboProduct.DataSource = dt;
                comboProduct.DisplayMember = "Product";
            }
        }
        private DataRow GetConfig(string customer, string product)
        {
            string query = @"
        SELECT Reel_Qty,Inner_Box_Qty, Outer_Box_Qty, Pallet_Box_Qty 
        FROM ScratchCard_Scanning_cust_master
        WHERE Customer=@c AND Product=@p";

            using (SqlConnection con = new SqlConnection(ConString))
            {
                SqlCommand cmd = new SqlCommand(query, con);
                cmd.Parameters.AddWithValue("@c", customer);
                cmd.Parameters.AddWithValue("@p", product);

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                DataTable dt = new DataTable();
                da.Fill(dt);

                return dt.Rows[0];
            }
        }
        private string AddLuhnDigit(string iccidWithoutLuhn)
        {
            int sum = 0;
            bool alternate = true;

            for (int i = iccidWithoutLuhn.Length - 1; i >= 0; i--)
            {
                int n = int.Parse(iccidWithoutLuhn[i].ToString());

                if (alternate)
                {
                    n *= 2;
                    if (n > 9) n -= 9;
                }

                sum += n;
                alternate = !alternate;
            }

            int luhn = (10 - (sum % 10)) % 10;

            return iccidWithoutLuhn + luhn.ToString();
        }
        private string IncrementIccid(string iccid, int increment)
        {
            System.Numerics.BigInteger big = System.Numerics.BigInteger.Parse(iccid);
            //big = big/10 + increment;
            big = big + increment;

            return big.ToString();
        }
        private DataTable CreateDataTable()
        {
            DataTable dt = new DataTable();

          
            dt.Columns.Add("ICCID", typeof(string));
            dt.Columns.Add("File_Name", typeof(string));
            dt.Columns.Add("Customer", typeof(string));
            dt.Columns.Add("Product", typeof(string));
            dt.Columns.Add("File_Uploaded", typeof(DateTime));
            dt.Columns.Add("UploadedBy", typeof(string));
            dt.Columns.Add("Inner_Box_No", typeof(int));
            dt.Columns.Add("Outter_Box_No", typeof(int));
            dt.Columns.Add("Pellet_No", typeof(int));
            dt.Columns.Add("Serial", typeof(int));
            dt.Columns.Add("Sequence_No", typeof(int));

            return dt;
        }
        private bool IsLotAlreadyProcessed(string lotNo)
        {
            string query = @"
        SELECT 1 
        FROM ScratchCard_Scanning WITH (NOLOCK)
        WHERE File_Name = @lotNo";

            using (SqlConnection con = new SqlConnection(ConString))
            using (SqlCommand cmd = new SqlCommand(query, con))
            {
                cmd.Parameters.AddWithValue("@lotNo", lotNo);
                con.Open();

                object result = cmd.ExecuteScalar();
                return result != null;
            }
        }

        private DataTable GenerateBulkData()
        {
            DataTable dt = CreateDataTable();

            DataRow config = GetConfig(comboCustomer.Text, comboProduct.Text);

            int innerQty1 = Convert.ToInt32(config["Inner_Box_Qty"]);
            int outerQty1 = Convert.ToInt32(config["Outer_Box_Qty"]);
            int palletQty1 = config["Pallet_Box_Qty"] == DBNull.Value
                            ? 0
                            : Convert.ToInt32(config["Pallet_Box_Qty"]);

            string startIccid = txtFirstICCID.Text;
            int totalQty = int.Parse(txtQty.Text);
            string customer = comboCustomer.Text;
            string product = comboProduct.Text;
            string lotNo = txtLotNo.Text;
            string user = username;

            DateTime now = DateTime.Now;

            for (int i = 0; i < totalQty; i++)
            {
                int srNo = i + 1;
                int sequenceNo = i + 1;

                string iccidBase = IncrementIccid(startIccid, i);
                //string finalIccid = AddLuhnDigit(iccidBase);

                int innerBoxNo = (i / innerQty1) + 1;
                int outerBoxNo = (i / outerQty1) + 1;
                int palletNo = palletQty1 > 0 ? (i / palletQty1) + 1 : 0;
                int serial = (i % innerQty1) + 1;

                dt.Rows.Add(

                    iccidBase,
                    lotNo,
                    customer,
                    product,
                    now,
                    user,
                    innerBoxNo,
                    outerBoxNo,
                    palletNo,
                    serial,
                    sequenceNo
                );
            }

            return dt;
        }
        private void BulkInsert(DataTable dt)
        {
            using (SqlConnection con = new SqlConnection(ConString))
            {
                con.Open();

                using (SqlBulkCopy bulk = new SqlBulkCopy(con))
                {
                    bulk.DestinationTableName = "ScratchCard_Scanning";

                    bulk.BatchSize = 10000;
                    bulk.BulkCopyTimeout = 600;

                  
                    bulk.ColumnMappings.Add("ICCID", "ICCID");
                    bulk.ColumnMappings.Add("File_Name", "File_Name");
                    bulk.ColumnMappings.Add("Customer", "Customer");
                    bulk.ColumnMappings.Add("Product", "Product");
                    bulk.ColumnMappings.Add("File_Uploaded", "File_Uploaded");
                    bulk.ColumnMappings.Add("UploadedBy", "UploadedBy");
                    bulk.ColumnMappings.Add("Inner_Box_No", "Inner_Box_No");
                    bulk.ColumnMappings.Add("Outter_Box_No", "Outter_Box_No");
                    bulk.ColumnMappings.Add("Pellet_No", "Pellet_No");
                    bulk.ColumnMappings.Add("Serial", "Serial");
                    bulk.ColumnMappings.Add("Sequence_No", "Sequence_No");

                    bulk.WriteToServer(dt);
                }
            }
        }


       
        private bool ValidateScanForm()
        {
            if (comboCustomer.SelectedIndex == 0)
            {
                MessageBox.Show("Select Customer");
                return false;
            }

            if (comboProduct.SelectedIndex == 0)
            {
                MessageBox.Show("Select Product");
                return false;
            }

            if (string.IsNullOrWhiteSpace(txtLotNo.Text))
            {
                MessageBox.Show("Enter Lot No");
                return false;
            }
            string iccid = txtFirstICCID.Text.Trim();

            if (string.IsNullOrWhiteSpace(iccid))
            {
                MessageBox.Show("ICCID is required");
                return false;
            }

            // Check numeric only
            if (!System.Text.RegularExpressions.Regex.IsMatch(iccid, @"^\d+$"))
            {
                MessageBox.Show("ICCID must contain digits only");
                return false;
            }

            //// Typical ICCID length check (19 or 20 digits)
            //if (iccid.Length < 18 || iccid.Length > 22)
            //{
            //    MessageBox.Show("ICCID length is invalid");
            //    return false;
            //}

            if (!int.TryParse(txtQty.Text, out _))
            {
                MessageBox.Show("Invalid Qty");
                return false;
            }

            return true;
        }

        private void das_tab_control_SelectedIndexChanged(object sender, EventArgs e)
        {
            try
            {
                if (das_tab_control.SelectedIndex == 2)
                {
                    

                    if (role == 1)
                    {
                        Log.Msg($"'{username}' moved on Report Tab.");
                        if(cb_repo.Items.Count==0)
                        {
                            cb_repo.Items.Add("--Please Select--");


                            cb_repo.Items.Add("Inner VS Card");
                            cb_repo.Items.Add("Outter VS Inner");
                            cb_repo.Items.Add("Pellet VS Outter");
                            cb_repo.SelectedIndex = 0;
                           
                        }

                        //// --- Initialize cb_file_label ---
                        //cb_report_file.Items.Clear();
                        //cb_report_file.Items.Add("--Please Select--");
                        //cb_report_file.SelectedIndex = 0;

                        //using (SqlConnection connection = new SqlConnection(ConString))
                        //{
                        //    connection.Open();
                        //    using (SqlCommand command = new SqlCommand("SELECT DISTINCT [File_Name] FROM ScratchCard_Scanning", connection))
                        //    {
                        //        using (SqlDataReader reader = command.ExecuteReader())
                        //        {
                        //            while (reader.Read())
                        //            {
                        //                cb_report_file.Items.Add(reader.GetString(0));
                        //            }
                        //        }
                        //    }
                        //}
                    }
                    else
                    {
                        MessageBox.Show("Access denied. You do not have permission to access this tab.");
                        das_tab_control.SelectedIndex = 0;
                    }
                }
                else if (das_tab_control.SelectedIndex == 1)
                {
                    Log.Msg($"'{username}' moved on Label Tab.");

                    ComboBinder.LoadCustomerProductFile(cb_cust_label, cb_product_label, cb_file_label);

                    // --- Initialize cb_po_label ---
                    cb_po_label.Items.Clear();
                    cb_po_label.Items.Add("--Please Select--");
                    cb_po_label.Items.Add("Inner VS Card");
                    cb_po_label.Items.Add("Outter VS Inner");
                    cb_po_label.Items.Add("Pellet VS Outter");
                    cb_po_label.SelectedIndex = 0;

                    //// --- Initialize cb_file_label ---
                    //cb_file_label.Items.Clear();
                    //cb_file_label.Items.Add("--Please Select--");
                    //cb_file_label.SelectedIndex = 0;

                    // --- Event: Move focus after cb_cust_label selection ---
                    cb_cust_label.SelectedIndexChanged += (s, args) =>
                    {
                        if (cb_cust_label.SelectedIndex > 0)
                        {
                            cb_po_label.Focus();
                        }
                    };

                    // --- Event: Update label13 & InnerBox based on cb_po_label selection ---
                    cb_po_label.SelectedIndexChanged += (s, args) =>
                    {
                        string selectedPO = cb_po_label.Text.Trim();

                        if (string.IsNullOrEmpty(selectedPO) || selectedPO == "--Please Select--")
                            return;
                        screen_reset();
                        switch (selectedPO)
                        {
                            case "Inner VS Card":
                                label13.Text = "Inner";
                                label15.Text = "Card";
                                break;
                            case "Outter VS Inner":
                                label13.Text = "Outter";
                                label15.Text = "Inner";
                                break;
                            case "Pellet VS Outter":
                                label13.Text = "Pellet";
                                label15.Text = "Outter";
                                break;
                        }

                        
                        cb_file_label.Focus();
                    };

                    // --- Event: Move focus to OutterBox after cb_file_label selection ---
                    cb_file_label.SelectedIndexChanged += (s, args) =>
                    {
                        if (cb_file_label.SelectedIndex > 0)
                        {
                            OutterBox.Focus();
                            data_count_refesh(cb_file_label.Text.Trim());
                        }
                    };
                }

                else if (das_tab_control.SelectedIndex == 3)
                {
                    Log.Msg($"'{username}' moved on Customer Configuration Tab.");
                    ComboBinder.LoadCustomerProduct(comboBox4, comboBox5);

                }


                else
                {
                    Log.Msg($"'{username}' moved on Upload Tab.");
                   // cb_File.Items.Clear();


                }
            }
            catch (Exception ex)
            {
                Log.Msg($"'{username}' Faced an issues during loading data from database " + ex.Message);
                Log.Msg($"Error while loading data from database : " + ex.Message);
            }


        }

       
        private void btnbrowse_Click(object sender, EventArgs e)
        {
            BrowseFileAndGetDirectoryPath();
            txtFile.Text = directoryPath;
        }

        private void btnupload_Click(object sender, EventArgs e)
        {
            if (string.IsNullOrEmpty(txtFile.Text) )
            {
                MessageBox.Show("Please enter field to proceed further.");
            }
            //else if (string.IsNullOrEmpty(txtFile.Text))
            //{
            //    MessageBox.Show("Please select path to proceed further");
            //}
            //else if(string.IsNullOrEmpty(txtPO.Text))
            //{
            //    MessageBox.Show("Please enter PO field.");
            //}
            else
            {






                try
                {
                    string filePath = txtFile.Text;
                    //string[] files = Directory.GetFiles(directoryPath, "*.xlsx");
                    int i = 0;
                    string err = "";
                    if ((Path.GetExtension(filePath) == ".xls" | Path.GetExtension(filePath) == ".xlsx") )
                    {

                        Log.Msg("Upload file " + filePath.ToString() + " Procesing");
                        UploadExcelToDatabase(filePath, username);
                    }
                    //else
                    //{
                    //    if (z == 0)
                    //    {
                    //        MessageBox.Show("Duplicate File Found!");
                    //    }
                    //    if (z == -1)
                    //    {
                    //        MessageBox.Show("Error Occoured!");
                    //    }
                    //}
                    //if (err == "")
                    //{
                    //    MessageBox.Show($"{i} Files are uploaded");
                    //    Database.run_procedure(txtPO.Text);
                    //    MessageBox.Show($"'{txtPO.Text}' PO data is processed sucessfully.");
                    //}
                    Log.Msg($"'{username}' has Upload {i} files with .");
                   
                }
                catch (Exception ex)
                {
                    Log.Msg($"'{username}' Faced an issues during uploading files " + ex.Message);
                    Log.Msg($"Error while uploding files : " + ex.Message);
                }
            }
        }



        public void UploadExcelToDatabase(string filePath, string uploadedBy)
        {
            try
            {
                string fileName = Path.GetFileName(filePath);

                string excelCS = string.Format(
                    ConfigurationManager.AppSettings["excelcon"], filePath);

                using (OleDbConnection con = new OleDbConnection(excelCS))
                {
                    con.Open();

                    // Get first sheet name
                    DataTable tables = con.GetOleDbSchemaTable(OleDbSchemaGuid.Tables, null);
                    if (tables.Rows.Count == 0)
                    {
                        MessageBox.Show("The workbook has no worksheets.");
                        return;
                    }

                    string sheet = tables.Rows[0]["TABLE_NAME"].ToString();

                    // Read Excel data
                    OleDbDataAdapter da = new OleDbDataAdapter("SELECT * FROM [" + sheet + "]", con);
                    DataTable dtExcel = new DataTable();
                    da.Fill(dtExcel);

                    // Database connection
                    string CS =  ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString;

                    using (SqlConnection sqlCon = new SqlConnection(CS))
                    {
                        sqlCon.Open();

                        // 🔍 Duplicate file check
                        SqlCommand cmdDupCheck = new SqlCommand(
                            "SELECT COUNT(1) FROM Filename_Duplicate_check WHERE Filename = @Filename", sqlCon);
                        cmdDupCheck.Parameters.AddWithValue("@Filename", fileName);
                        int duplicateCount = (int)cmdDupCheck.ExecuteScalar();

                        if (duplicateCount > 0)
                        {
                            MessageBox.Show("This file has already been uploaded.\nDuplicate file detected: " + fileName,
                                            "Duplicate File",
                                            MessageBoxButtons.OK,
                                            MessageBoxIcon.Warning);
                            return;
                        }

                        // Get database table schema (columns)
                        SqlCommand cmdSchema = new SqlCommand("SELECT TOP 0 * FROM ScratchCard_Scanning", sqlCon);
                        SqlDataAdapter daSchema = new SqlDataAdapter(cmdSchema);
                        DataTable dtSchema = new DataTable();
                        daSchema.Fill(dtSchema);

                        // Get common columns
                        var commonCols = dtExcel.Columns.Cast<DataColumn>()
                            .Select(c => c.ColumnName)
                            .Intersect(dtSchema.Columns.Cast<DataColumn>().Select(c => c.ColumnName))
                            .ToList();

                        if (commonCols.Count == 0)
                        {
                            MessageBox.Show("No matching columns found between Excel and database.");
                            return;
                        }

                        // Create a filtered datatable with only matching columns
                        DataTable dtFiltered = new DataTable();
                        foreach (string col in commonCols)
                            dtFiltered.Columns.Add(col, dtExcel.Columns[col].DataType);

                        foreach (DataRow dr in dtExcel.Rows)
                        {
                            DataRow newRow = dtFiltered.NewRow();
                            foreach (string col in commonCols)
                                newRow[col] = dr[col];
                            dtFiltered.Rows.Add(newRow);
                        }

                        // Bulk insert only matching columns
                        using (SqlBulkCopy bulkInsert = new SqlBulkCopy(sqlCon))
                        {
                            bulkInsert.DestinationTableName = "ScratchCard_Scanning";

                            foreach (string col in commonCols)
                                bulkInsert.ColumnMappings.Add(col, col);

                            bulkInsert.WriteToServer(dtFiltered);
                        }

                        // ✅ Update filename after successful upload
                        SqlCommand cmdUpdate = new SqlCommand(
                            "UPDATE ScratchCard_Scanning SET File_Name = @FileName, File_Uploaded = GETDATE(), UploadedBy = @UploadedBy WHERE File_Name IS NULL",
                            sqlCon);
                        cmdUpdate.Parameters.AddWithValue("@FileName", fileName);
                        cmdUpdate.Parameters.AddWithValue("@UploadedBy", uploadedBy);
                        cmdUpdate.ExecuteNonQuery();

                        // ✅ Insert record into duplicate check table
                        SqlCommand cmdInsertDup = new SqlCommand(
                            "INSERT INTO Filename_Duplicate_check (Date, Folder_locaton, Filename, Header, Uploaded_By, DateTime) " +
                            "VALUES (GETDATE(), @FolderLocation, @Filename, 'Uploaded', @UploadedBy, GETDATE())", sqlCon);
                        cmdInsertDup.Parameters.AddWithValue("@FolderLocation", Path.GetDirectoryName(filePath));
                        cmdInsertDup.Parameters.AddWithValue("@Filename", fileName);
                        cmdInsertDup.Parameters.AddWithValue("@UploadedBy", uploadedBy);
                        cmdInsertDup.ExecuteNonQuery();


                        // ✅ Run stored procedure after upload success
                        using (SqlCommand cmdProc = new SqlCommand("GSM_Kit_Scanning_update_kit_no", sqlCon))
                        {
                            cmdProc.CommandType = CommandType.StoredProcedure;
                            cmdProc.Parameters.AddWithValue("@tableName", "ScratchCard_Scanning");
                            cmdProc.Parameters.AddWithValue("@filename", fileName);
                            cmdProc.CommandTimeout = 1500; // 5 mins, in case procedure takes time
                            cmdProc.ExecuteNonQuery();
                        }

                        MessageBox.Show("File successfully uploaded and recorded in duplicate check table.");
                        txtFile.Text = "";

                    }
                }
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message, "Upload Error", MessageBoxButtons.OK, MessageBoxIcon.Error);
                Log.Msg(ex.Message);
            }
        }

        private void btndelfile_Click(object sender, EventArgs e)
        {
            if (cb_File.SelectedIndex != 0)
            {
                try
                {
                    Database.delete_records("", cb_File.Text.Trim());
                    Log.Msg($"'{username}' has deleted all the records where PO is {""} and File is {cb_File.Text.Trim()}.");
                    var dtFile = ComboBoxService.GetFiles(comboCustomer.Text, comboProduct.Text);
                    ComboBinder.BindCombo(cb_File, dtFile, "File_Name", "--Select File--");
                }
                catch (Exception ex)
                {
                    Log.Msg($"'{username}' Faced an issues during deletion of the records fileswise " + ex.Message);
                    MessageBox.Show(ex.Message);
                }
            }
            else
            {
                MessageBox.Show("Please Select value of PO and File Both.");
            }
        }
        public static void BrowseFileAndGetDirectoryPath()
        {
            OpenFileDialog openFileDialog = new OpenFileDialog();
            openFileDialog.InitialDirectory = "C:\\"; 
            openFileDialog.Filter = "CPD files (*.xlsx)|*.xlsx"; 
            openFileDialog.RestoreDirectory = true; 
            DialogResult result = openFileDialog.ShowDialog();
            if (result == DialogResult.OK)
            {
                try
                {
                    directoryPath = System.IO.Path.GetFullPath(openFileDialog.FileName);
                }
                catch (Exception ex)
                {
                    Console.WriteLine("An error occurred: " + ex.Message);
                }
            }
        }

        private void pictureBox6_Click(object sender, EventArgs e)
        {
            this.Hide();
            Login login = new Login();
            if (previousState == FormWindowState.Maximized)
                login.WindowState = FormWindowState.Maximized;
            else if (previousState == FormWindowState.Minimized)
                login.WindowState = FormWindowState.Minimized;
            login.ShowDialog();
            this.Close();
        }

        private void Dashboard_Load(object sender, EventArgs e)
        {
            try
            {
                
            }
            catch (Exception ex)
            {
                Log.Msg($"'{username}' Faced an issues during loading data from database " + ex.Message);
                MessageBox.Show(ex.Message);
            }
        }

       

        
        private void cb_cust_SelectedIndexChanged(object sender, EventArgs e)
        {

        }

       
        public static void ConvertDataTableToNonEditableExcel(DataTable dataTable, string excelFilePath)
        {
            using (var workbook = new XLWorkbook())
            {
                var worksheet = workbook.Worksheets.Add("Sheet1");
                int columnIndex = 1;
                foreach (DataColumn column in dataTable.Columns)
                {
                    worksheet.Cell(1, columnIndex).Value = column.ColumnName;
                    columnIndex++;
                }
                int rowIndex = 2;
                foreach (DataRow row in dataTable.Rows)
                {
                    columnIndex = 1;
                    foreach (var cellValue in row.ItemArray)
                    {
                        worksheet.Cell(rowIndex, columnIndex).Value = cellValue.ToString();
                        columnIndex++;
                    }
                    rowIndex++;
                }
                // Auto-adjust all column widths
                worksheet.Columns().AdjustToContents();
                worksheet.Protect();
                workbook.SaveAs(excelFilePath);
            }
        }

      

        private void txt_icicid_KeyDown(object sender, KeyEventArgs e)
        {
            if (e.KeyCode == Keys.Enter)
            {
                try
                {
                    //removing product 
                    if (cb_cust.SelectedIndex > 0 && cb_product.SelectedIndex > 0 && comboBox1.SelectedIndex > 0)
                        //if (cb_cust.SelectedIndex > 0  && comboBox1.SelectedIndex > 0)
                    {
                        if(Database.DupCheck(txt_icicid.Text, comboBox1.Text.Trim()))
                        {
                            MessageBox.Show("ICCID is already Scanned.");
                        }
                        dg_show.DataSource = Database.getdetails(txt_icicid.Text, cb_product.Text.Trim(), username, comboBox1.Text.Trim());
                        List<string> list = Database.getICICIDS(txt_icicid.Text);
                        if (list != null && list.Count > 0)
                        {
                            txt_before.Text = list[0];
                            txt_after.Text = list[list.Count - 1];
                            if (txt_before.Text == txt_icicid.Text)
                            {
                                txt_before.Text = "";
                            }
                            if (txt_after.Text == txt_icicid.Text)
                            {
                                txt_after.Text = "";
                            }
                        }
                        else
                        {
                            MessageBox.Show("ICICID not found.");
                        }
                    }
                    else
                    {
                        MessageBox.Show("Please select each item to procced further.");
                    }


                }
                catch (Exception ex)
                {
                    Log.Msg($"'{username}' Faced an issues during ICICID Scanning " + ex.Message);
                    MessageBox.Show(ex.Message);
                }
            }   
        }

        private void pictureBox9_Click(object sender, EventArgs e)
        {
            AddCustomer add=new AddCustomer();
            DialogResult dr= add.ShowDialog();
            if (dr == DialogResult.OK)
            {
                try
                {
                    cb_cust.Items.Clear();
                    cb_cust.Items.Add("--Please Select--");
                    cb_cust.SelectedIndex = 0;
                    using (SqlConnection connection = new SqlConnection(ConString))
                    {
                        connection.Open();
                        using (SqlCommand command = new SqlCommand("Select Distinct Customer FROM [ScratchCard_Scanning_cust_master]", connection))
                        {
                            using (SqlDataReader reader = command.ExecuteReader())
                            {
                                if (reader.HasRows)
                                {
                                    while (reader.Read())
                                    {
                                        cb_cust.Items.Add(reader.GetString(0)); // Assuming column type is string
                                    }
                                }
                            }
                        }
                    }
                    comboBox1.Items.Clear();
                    comboBox1.Items.Add("--Please Select--");
                    comboBox1.SelectedIndex = 0;
                    using (SqlConnection connection = new SqlConnection(ConString))
                    {
                        connection.Open();
                        using (SqlCommand command = new SqlCommand("Select Distinct PO FROM [WBOIT_DATA]", connection))
                        {
                            using (SqlDataReader reader = command.ExecuteReader())
                            {
                                if (reader.HasRows)
                                {
                                    while (reader.Read())
                                    {
                                        comboBox1.Items.Add(reader.GetString(0));
                                    }
                                }
                            }
                        }
                    }
                }
                catch (Exception ex)
                {
                    Log.Msg($"'{username}' Faced an issues during loading data from database " + ex.Message);
                    MessageBox.Show(ex.Message);
                }
            }

        }

        private void label15_Click(object sender, EventArgs e)
        {

        }

        
        private void data_count_refesh(string filename)
        {
            try
            {




                var counts = Database.data_countstatus(filename);
                foreach (var count in counts)
                {
                    string selectedPO = cb_po_label.Text.Trim();

                    if (string.IsNullOrEmpty(selectedPO) || selectedPO == "--Please Select--")
                        return;

                    switch (selectedPO)
                    {
                        case "Inner VS Card":

                            richTextBox2.Text = ($"Total_Inner : {count.Total_Inner}\n" +
                                $"Total_Inner_Pending : {count.Total_Inner_Pending}\n" +
                                $"Total_Inner_OK : {count.Total_Inner_OK}\n");

                            break;
                        case "Outter VS Inner":

                            richTextBox2.Text = ($"Total_Outter : {count.Total_Outter}\n" +
                              $"Total_Outter_Pending : {count.Total_Outter_Pending}\n" +
                              $"Total_Outter_OK : {count.Total_Outter_OK}\n");
                            break;
                        case "Pellet VS Outter":
                            richTextBox2.Text = ($"Total_Pellet : {count.Total_Pellet}\n" +
                   $"Total_Pellet_Pending : {count.Total_Pellet_Pending}\n" +
                   $"Total_Pellet_OK : {count.Total_Pellet_OK}\n");

                            break;
                    }


                  



               

                                 

                }




                //richTextBox2.Text = ($"PO: {count.PO} \nTotal OBN: {count.TotalDistinctCount} \nScanned OBN: {count.DistinctScannedCount} \nPending OBN: {count.DistinctPendingCount}");
                //}
            }
            catch (Exception ex)
            {
                Log.Msg($"'{username}' Faced an issues during loading data from database " + ex.Message);
                MessageBox.Show(ex.Message);
            }
        }
       

        private void OutterBox_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode == Keys.Enter) // '\r' represents the Enter key
                {

                    int count = 0;

                    pendingSet.Clear();
                    scannedSet.Clear();
                    scannedList.Clear();
                    DataRow config = GetConfig(cb_cust_label.Text, cb_product_label.Text);

                    innerQty = Convert.ToInt32(config["Inner_Box_Qty"]);
                    outerQty = Convert.ToInt32(config["Outer_Box_Qty"]);
                    palletQty = config.Field<int?>("Pallet_Box_Qty") ?? 0;
                    Reel_Qty = config.Field<int?>("Reel_Qty") ?? 0;


                    selectedPO = cb_po_label.Text.Trim();
                    data_count_refesh(cb_file_label.Text.Trim());
                    label19.Text = OutterBox.Text.Trim();
                    selectedfile = "";
                    string outter_data = OutterBox.Text.Trim();

                    string selectedfiles = cb_file_label.Text.Trim();

                    string labelType = "";

                    string box_no = "";

                    switch (selectedPO)
                    {
                        case "Inner VS Card":
                            labelType = "Inner";

                            box_no = Database.sql_data_value("select [Inner_Box_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Inner_Box_No");
                            break;

                        case "Outter VS Inner":
                            labelType = "Outter";

                            box_no = Database.sql_data_value("select [Outter_Box_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Outter_Box_No");
                            break;

                        case "Pellet VS Outter":
                            labelType = "Pellet";

                            box_no = Database.sql_data_value("select [Pellet_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Pellet_No");
                            break;

                        default:
                            return;
                    }




                    count += 1;
                    string data_1 = "";



                    string selectedfileaname = cb_file_label.Text.Trim();
                    string data_outter_iccid = OutterBox.Text.Trim();
                    if (string.IsNullOrEmpty(selectedPO) || selectedPO == "--Please Select--")
                        return;



                    // Get valid ICCID list for validation
                    var iccidList = Database.outter_iccid_list(selectedfileaname, selectedPO, innerQty, outerQty, palletQty)
                        .Select(x => x.ICCID)
                        .ToList();

                    if (iccidList.Contains(data_outter_iccid))
                    {


                        scanneddata_count_refresh(selectedfileaname, selectedPO, OutterBox.Text.Trim(), innerQty, outerQty, palletQty, Reel_Qty);

                        //OutterBox.Visible = false;
                        InnerBox.Focus();
                        if (pending_scanned_data == "")
                        {
                            richTextBox1.BackColor = Color.LightBlue;
                            richTextBox1.ForeColor = Color.Black;
                            richTextBox1.Text = $"{labelType} label for box no {box_no} matched successfully!";
                            //OutterBox.Visible = true;
                            OutterBox.Text = "";
                            OutterBox.Focus();
                        }

                    }

                    else
                    {
                        richTextBox1.BackColor = Color.Red;
                        richTextBox1.ForeColor = Color.Black;
                        richTextBox1.Text = $"Wrong {labelType} Iccid scanned!";
                        //OutterBox.Visible = true;
                        OutterBox.Text = "";
                        OutterBox.Focus();

                    }

                }

            }
            catch (Exception ex)
            {
                MessageBox.Show(ex.Message);
                MessageBox.Show(ex.StackTrace);
                Log.Msg(ex.Message);
                //WriteLog.Log($"Exception during label no{label_data} scan  for file " + CB_File_Select.Text + " Error: " + ex.ToString());
            }

        }

        private void InnerBox_KeyDown(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Enter)
                    return;




                string data = InnerBox.Text.Trim();
                string outter_data = OutterBox.Text.Trim();
                string data_pending = Outter_Box_text.Text.Trim();
                string data_scanned = Inner_Box_text.Text.Trim();
                string selectedPO = cb_po_label.Text.Trim();
                string selectedfiles = cb_file_label.Text.Trim();


                if (string.IsNullOrEmpty(selectedPO) || selectedPO == "--Please Select--")
                    return;

                string labelType = "", labeType_big = "";
                string alreadyScannedMsg = "";
                string wrongLabelMsg = "";
                string box_no = "";
                switch (selectedPO)
                {
                    case "Inner VS Card":
                        labelType = "Card";
                        labeType_big = "Inner";
                        alreadyScannedMsg = "Card label already scanned.";
                        wrongLabelMsg = "Wrong Card label scanned!";
                        box_no = Database.sql_data_value("select [Inner_Box_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Inner_Box_No");
                        break;

                    case "Outter VS Inner":
                        labelType = "Inner";
                        labeType_big = "Outter";
                        alreadyScannedMsg = "Inner label already scanned.";
                        wrongLabelMsg = "Wrong Inner label scanned!";
                        box_no = Database.sql_data_value("select [Outter_Box_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Outter_Box_No");
                        break;

                    case "Pellet VS Outter":
                        labelType = "Outter";
                        labeType_big = "Pellet";
                        alreadyScannedMsg = "Outter label already scanned.";
                        wrongLabelMsg = "Wrong Outter label scanned!";
                        box_no = Database.sql_data_value("select [Pellet_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Pellet_No");
                        break;

                    default:
                        return;
                }

                // ✅ If scanned correctly
                if (pendingSet.Contains(data))
                {
                    int dataresult = Database.Update_Match_Status_box(selectedPO, data, selectedfiles, username,Reel_Qty);
                    if (dataresult != -1)
                    {

                        pendingSet.Remove(data);
                        scannedSet.Add(data);
                        scannedList.Insert(0, data); // newest first
                        //data_count_refesh(selectedfiles);
                        //scanneddata_count_refresh(selectedfiles, cb_po_label.Text.Trim(), outter_data, innerQty, outerQty, palletQty);
                        Outter_Box_text.Text = string.Join("\n", pendingSet);
                        Inner_Box_text.Text = $"Last Scanned: "+string.Join("\n", scannedList.Take(50));
                        pending_scanned_data = Outter_Box_text.Text.TrimEnd();
                        if (pending_scanned_data == "")
                        {
                            richTextBox1.BackColor = Color.LightBlue;
                            richTextBox1.ForeColor = Color.Black;
                            richTextBox1.Text = $"{labeType_big} label for box no {box_no} matched successfully!";
                            //OutterBox.Visible = true;
                            OutterBox.Text = "";
                            OutterBox.Focus();
                            // ✅ Common cleanup and focus
                            InnerBox.Clear();

                            return;
                        }
                        else
                        {
                            richTextBox1.BackColor = Color.LightGreen;
                            richTextBox1.ForeColor = Color.Black;
                            richTextBox1.Text = $"{labelType} label matched successfully!";
                        }
                    }

                }
                // ⚠️ If already scanned (duplicate)
                else if (scannedSet.Contains(data))
                {
                    richTextBox1.BackColor = Color.Orange;
                    richTextBox1.ForeColor = Color.White;
                    richTextBox1.Text = alreadyScannedMsg;
                }
                // ❌ Wrong scan
                else
                {
                    richTextBox1.BackColor = Color.Red;
                    richTextBox1.ForeColor = Color.White;
                    richTextBox1.Text = wrongLabelMsg;
                }

                // ✅ Common cleanup and focus
                InnerBox.Clear();
                InnerBox.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}\n{ex.StackTrace}");
                Log.Msg(ex.Message);
            }
        }
        private void InnerBox_KeyDown_old_working_2301226(object sender, KeyEventArgs e)
        {
            try
            {
                if (e.KeyCode != Keys.Enter)
                    return;
                
                
               
                
                string data = InnerBox.Text.Trim();
                string outter_data = OutterBox.Text.Trim();
                string data_pending = Outter_Box_text.Text.Trim();
                string data_scanned = Inner_Box_text.Text.Trim();
                string selectedPO = cb_po_label.Text.Trim();
                string selectedfiles = cb_file_label.Text.Trim();


                if (string.IsNullOrEmpty(selectedPO) || selectedPO == "--Please Select--")
                    return;

                string labelType = "", labeType_big = "";
                string alreadyScannedMsg = "";
                string wrongLabelMsg = "";
                string box_no = "";
                switch (selectedPO)
                {
                    case "Inner VS Card":
                        labelType = "Card";
                        labeType_big = "Inner";
                        alreadyScannedMsg = "Card label already scanned.";
                        wrongLabelMsg = "Wrong Card label scanned!";
                        box_no = Database.sql_data_value("select [Inner_Box_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Inner_Box_No");
                        break;

                    case "Outter VS Inner":
                        labelType = "Inner";
                        labeType_big = "Outter";
                        alreadyScannedMsg = "Inner label already scanned.";
                        wrongLabelMsg = "Wrong Inner label scanned!";
                        box_no = Database.sql_data_value("select [Outter_Box_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Outter_Box_No");
                        break;

                    case "Pellet VS Outter":
                        labelType = "Outter";
                        labeType_big = "Pellet";
                        alreadyScannedMsg = "Outter label already scanned.";
                        wrongLabelMsg = "Wrong Outter label scanned!";
                        box_no = Database.sql_data_value("select [Pellet_No] from ScratchCard_Scanning where [File_Name] = '" + selectedfiles + "' and ICCID ='" + outter_data + "'  ", "Pellet_No");
                        break;

                    default:
                        return;
                }

                // ✅ If scanned correctly
                if (data_pending.Contains(data))
                {
                    int dataresult = Database.Update_Match_Status_box(selectedPO, data, selectedfiles, username, Reel_Qty);
                    if (dataresult != -1)
                    {
                     
                        data_count_refesh(selectedfiles);
                        scanneddata_count_refresh(selectedfiles, cb_po_label.Text.Trim(), outter_data , innerQty, outerQty, palletQty, Reel_Qty);

                        if (pending_scanned_data == "")
                        {
                            richTextBox1.BackColor = Color.LightBlue;
                            richTextBox1.ForeColor = Color.Black;
                            richTextBox1.Text = $"{labeType_big} label for box no {box_no} matched successfully!";
                            //OutterBox.Visible = true;
                            OutterBox.Text = "";
                            OutterBox.Focus();
                            // ✅ Common cleanup and focus
                            InnerBox.Clear();

                            return;
                        }
                        else
                        {
                            richTextBox1.BackColor = Color.LightGreen;
                            richTextBox1.ForeColor = Color.Black;
                            richTextBox1.Text = $"{labelType} label matched successfully!";
                        }
                    }

                }
                // ⚠️ If already scanned (duplicate)
                else if (data_scanned.Contains(data))
                {
                    richTextBox1.BackColor = Color.Orange;
                    richTextBox1.ForeColor = Color.White;
                    richTextBox1.Text = alreadyScannedMsg;
                }
                // ❌ Wrong scan
                else
                {
                    richTextBox1.BackColor = Color.Red;
                    richTextBox1.ForeColor = Color.White;
                    richTextBox1.Text = wrongLabelMsg;
                }

                // ✅ Common cleanup and focus
                InnerBox.Clear();
                InnerBox.Focus();
            }
            catch (Exception ex)
            {
                MessageBox.Show($"Error: {ex.Message}\n{ex.StackTrace}");

                Log.Msg(ex.Message);
            }
        }


        private void scanneddata_count_refresh(string selectedfileaname, string selectedPO,string iccid_scanned , int innerqty, int outterqty, int pelletqty, int reelqty)
        {

            var results = Database.iccid_cross_check_value_true(selectedfileaname, selectedPO, iccid_scanned, innerqty, outterqty, pelletqty, reelqty);

            // Clear old text first
            Inner_Box_text.Clear();

            // Display each ICCID in a new line
            foreach (var item in results)
            {
                Inner_Box_text.AppendText(item.ICCID + Environment.NewLine);
                scannedSet.Add(item.ICCID);
                scannedList.Insert(0, item.ICCID);
            }


            results = Database.iccid_cross_check_value_isnull(selectedfileaname, selectedPO, iccid_scanned, innerqty, outterqty, pelletqty, reelqty);

            // Clear old text first
            Outter_Box_text.Clear();

            // Display each ICCID in a new line
            foreach (var item in results)
            {
                Outter_Box_text.AppendText(item.ICCID + Environment.NewLine);
                pendingSet.Add(item.ICCID);
            }
            pending_scanned_data = Outter_Box_text.Text.TrimEnd();

        }

        private void screen_reset()
        {
            OutterBox.Text = string.Empty;
            InnerBox.Text = string.Empty;
            Outter_Box_text.Text = string.Empty;
            richTextBox1.Text = string.Empty;
            Inner_Box_text.Text = string.Empty;
            label19.Text = string.Empty;

        }

       
        private void label11_Click(object sender, EventArgs e)
        {

        }

        private void roundButton2_Click(object sender, EventArgs e)
        {
            if ((cb_repo.SelectedIndex != 0) && (cb_report_file.SelectedIndex!=0))            {
                try
                {


                    string selectedPO = cb_repo.Text.Trim();
                    string selectedfiles = cb_report_file.Text.Trim();
                    string qry = "";

                    if (string.IsNullOrEmpty(selectedPO) || selectedPO == "--Please Select--")
                        return;

                    string labelType = "", labeType_big = "";
                    string alreadyScannedMsg = "";
                    string wrongLabelMsg = "";
                    string box_no = "";
                    switch (selectedPO)
                    {
                        case "Inner VS Card":
                            qry = $@"DECLARE @ReelQty INT;

                                -- Get Reel Quantity
                                SELECT @ReelQty = Reel_Qty
                                FROM ScratchCard_Scanning_cust_master
                                WHERE [Customer]='{cbxCustomer.Text}' and [Product]='{cbxProduct.Text}'

                                ;WITH ReelData AS
                                (
                                    SELECT
                                        Inner_Box_No,
                                        ICCID,
                                        Inner_Box_IsOK,
                                        ROW_NUMBER() OVER (
                                            PARTITION BY Inner_Box_No
                                            ORDER BY ICCID
                                        ) AS rn
                                    FROM ScratchCard_Scanning
                                    WHERE File_Name = @filename_selected
                                ),
                                FirstCardPerReel AS
                                (
                                    SELECT
                                        Inner_Box_No,
                                        ICCID,
                                        Inner_Box_IsOK
                                    FROM ReelData
                                    WHERE (rn - 1) % @ReelQty = 0
                                )
                                SELECT
                                    Inner_Box_No,
                                    STRING_AGG(
                                        CASE 
                                            WHEN Inner_Box_IsOK IS NOT NULL 
                                            THEN CAST(ICCID AS VARCHAR(100)) 
                                        END, 
                                        ', '
                                    ) AS Inner_Box_OK,
                                    STRING_AGG(
                                        CASE 
                                            WHEN Inner_Box_IsOK IS NULL 
                                            THEN CAST(ICCID AS VARCHAR(100)) 
                                        END, 
                                        ', '
                                    ) AS Inner_Box_Pending
                                FROM FirstCardPerReel
                                GROUP BY Inner_Box_No
                                ORDER BY Inner_Box_No;
                                ";
                            break;

                        case "Outter VS Inner":
                            qry = $@"select Outter_Box_No,[Inner_Box_No], [File_Name], [Customer], [Product],  [UploadedBy],File_Uploaded, Outter_Box_ScannedBy,Outter_Box_ScannedDateTime  ,  Outter_Box_System_Name from ScratchCard_Scanning where File_Name = @filename_selected
      group by Outter_Box_No,[Inner_Box_No], [File_Name], [Customer], [Product],  [UploadedBy],File_Uploaded, Outter_Box_ScannedBy,Outter_Box_ScannedDateTime,  Outter_Box_System_Name
      order by Outter_Box_No,[Inner_Box_No], [File_Name], [Customer], [Product],  [UploadedBy],File_Uploaded, Outter_Box_ScannedBy,Outter_Box_ScannedDateTime,  Outter_Box_System_Name";
                            break;
                        
                        case "Pellet VS Outter":
                            qry = $@"	   select Pellet_No,Outter_Box_No, [File_Name], [Customer], [Product],  [UploadedBy],File_Uploaded, Pellet_Box_ScannedBy,Pellet_Box_ScannedDateTime  ,  Pellet_Box_System_Name from ScratchCard_Scanning where File_Name = @filename_selected
      group by Pellet_No,Outter_Box_No, [File_Name], [Customer], [Product],  [UploadedBy],File_Uploaded, Pellet_Box_ScannedBy,Pellet_Box_ScannedDateTime,  Pellet_Box_System_Name
      order by Pellet_No,Outter_Box_No, [File_Name], [Customer], [Product],  [UploadedBy],File_Uploaded, Pellet_Box_ScannedBy,Pellet_Box_ScannedDateTime,  Pellet_Box_System_Name";
                            break;

                        default:
                            return;
                    }


                    DataTable dt = new DataTable();
                    using (SqlConnection connection = new SqlConnection(ConString))
                    {
                        connection.Open();
                        using (SqlCommand command = new SqlCommand(qry, connection))
                        {
                            command.Parameters.AddWithValue("@filename_selected", selectedfiles);
                            command.CommandType = CommandType.Text;
                            using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                            {
                                adapter.Fill(dt);
                            }
                        }
                    }
                    string folder = ConfigurationManager.AppSettings["ReportFilePath"];
                    if (!Directory.Exists(folder))
                    {
                        Directory.CreateDirectory(folder);
                    }
                    string fileName = Path.Combine(folder, $"Label_Report_{selectedfiles}_{selectedPO}_{DateTime.Now.ToString("dd-MM-yyyy")}.xlsx");
                    ConvertDataTableToNonEditableExcel(dt, fileName);
                    Log.Msg($"'{username}' has dowmnloaded the report for  {selectedfiles}_{ selectedPO}");
                    MessageBox.Show($"Data exported successfully!\n Location : {folder} \n{fileName}.");
                }
                catch (Exception ex)
                {
                    Log.Msg($"'{username}' Faced an issues during dowmnloading the report " + ex.Message);
                    MessageBox.Show(ex.Message);
                }
            }
        }

        private void tabPage1_Click(object sender, EventArgs e)
        {

        }

        private void groupBox1_Enter(object sender, EventArgs e)
        {

        }

        private void textBox1_TextChanged(object sender, EventArgs e)
        {

        }

        private void label21_Click(object sender, EventArgs e)
        {

        }

        private void Create_Customer_Click(object sender, EventArgs e)
        {
            try
            {
                if (!ValidateInputs())
                    return;

                if (IsDuplicate(txtCustomerName.Text.Trim(), txtProductName.Text.Trim()))
                {
                    MessageBox.Show("Duplicate entry found for this Customer + Product");
                    return;
                }

                InsertData();
                this.Close();
                Login login = new Login();
                login.Show();
            }
            catch (Exception ex)
            {
                MessageBox.Show("Error: " + ex.Message);
                Log.Msg(ex.Message);
            }
            
        }
        private bool ValidateInputs()
        {
            if (string.IsNullOrWhiteSpace(txtCustomerName.Text))
            {
                MessageBox.Show("Customer name is required");
                return false;
            }

            if (string.IsNullOrWhiteSpace(txtProductName.Text))
            {
                MessageBox.Show("Product name is required");
                return false;
            }

            if (comboBox3.SelectedIndex == -1)
            {
                MessageBox.Show("Please select Card Form Factor");
                return false;
            }

            if (comboBox2.SelectedIndex == -1)
            {
                MessageBox.Show("Please select ICCID Type");
                return false;
            }

            // Numeric validation
            if (!ValidateOptionalInt(txtReelQty.Text, "Reel Qty")) return false;
            if (!ValidateRequiredInt(txtInnerQty.Text, "Inner Box Qty")) return false;
            if (!ValidateRequiredInt(txtOuterQty.Text, "Outer Box Qty")) return false;
            if (!ValidateOptionalInt(txtPalletQty.Text, "Pallet Box Qty")) return false;

            // ---------- NEW VALIDATION ADDED HERE ----------

            int innerQty = int.Parse(txtInnerQty.Text);
            int outerQty = int.Parse(txtOuterQty.Text);

            if (innerQty == 0)
            {
                MessageBox.Show("Inner Box Qty cannot be zero");
                return false;
            }

            if (outerQty % innerQty != 0)
            {
                MessageBox.Show("Outer Box Qty must be divisible by Inner Box Qty");
                return false;
            }

            // Pallet Qty validation – only when value is entered
            if (!string.IsNullOrWhiteSpace(txtPalletQty.Text))
            {
                int palletQty = int.Parse(txtPalletQty.Text);

                if (palletQty % outerQty != 0)
                {
                    MessageBox.Show("Pallet Box Qty must be divisible by Outer Box Qty");
                    return false;
                }
            }
            // ----------------------------------------------

            return true;
        }
        

        private bool IsDuplicate(string customer, string product)
        {
            string query = @"
        SELECT COUNT(*) 
        FROM ScratchCard_Scanning_cust_master 
        WHERE Customer = @customer 
        AND Product = @product";

            using (SqlConnection con = new SqlConnection(ConString))
            {
                using (SqlCommand cmd = new SqlCommand(query, con))
                {
                    cmd.Parameters.AddWithValue("@customer", customer);
                    cmd.Parameters.AddWithValue("@product", product);

                    con.Open();
                    int count = (int)cmd.ExecuteScalar();

                    return count > 0;
                }
            }
        }

        private void ClearForm()
        {
            txtCustomerName.Clear();
            txtProductName.Clear();
            txtReelQty.Clear();
            txtInnerQty.Clear();
            txtOuterQty.Clear();
            txtPalletQty.Clear();

            comboBox2.SelectedIndex = -1;
            comboBox3.SelectedIndex = -1;
        }

        private void InsertData()
        {
            string query = @"
        INSERT INTO ScratchCard_Scanning_cust_master
        (
            Customer,
            Product,
            Card_Form_Factor,
            Reel_Qty,
            Inner_Box_Qty,
            Outer_Box_Qty,
            Pallet_Box_Qty,
            ICCID_Type
        )
        VALUES
        (
            @Customer,
            @Product,
            @CardFormFactor,
            @ReelQty,
            @InnerQty,
            @OuterQty,
            @PalletQty,
            @ICCIDType
        )";

            using (SqlConnection con = new SqlConnection(ConString))
            {
                using (SqlCommand cmd = new SqlCommand(query, con))
                {
                    cmd.Parameters.AddWithValue("@Customer", txtCustomerName.Text.Trim());
                    cmd.Parameters.AddWithValue("@Product", txtProductName.Text.Trim());
                    cmd.Parameters.AddWithValue("@CardFormFactor", comboBox3.Text);
                    cmd.Parameters.AddWithValue("@ICCIDType", comboBox2.Text);

                    // Optional numeric handling
                    cmd.Parameters.AddWithValue("@ReelQty",
                        string.IsNullOrWhiteSpace(txtReelQty.Text) ? (object)DBNull.Value : int.Parse(txtReelQty.Text));

                    cmd.Parameters.AddWithValue("@InnerQty", int.Parse(txtInnerQty.Text));
                    cmd.Parameters.AddWithValue("@OuterQty", int.Parse(txtOuterQty.Text));

                    cmd.Parameters.AddWithValue("@PalletQty",
                        string.IsNullOrWhiteSpace(txtPalletQty.Text) ? (object)DBNull.Value : int.Parse(txtPalletQty.Text));

                    con.Open();
                    cmd.ExecuteNonQuery();

                    MessageBox.Show("Data Inserted Successfully.Please login again.");
                    ClearForm();
                }
            }
        }

        private void upload_Click(object sender, EventArgs e)
        {

        }

        private bool ValidateRequiredInt(string value, string fieldName)
        {
            if (string.IsNullOrWhiteSpace(value))
            {
                MessageBox.Show(fieldName + " is required");
                return false;
            }

            if (!int.TryParse(value, out _))
            {
                MessageBox.Show(fieldName + " must be numeric");
                return false;
            }

            return true;
        }

        private bool ValidateOptionalInt(string value, string fieldName)
        {
            if (string.IsNullOrWhiteSpace(value))
                return true;

            if (!int.TryParse(value, out _))
            {
                MessageBox.Show(fieldName + " must be numeric");
                return false;
            }

            return true;
        }

        private void btnGenerate_Click(object sender, EventArgs e)
        {

            if (!ValidateScanForm())
                return;
            
            string lotNo = txtLotNo.Text.Trim();
            //string username = username;

            try
            {
                if (IsLotAlreadyProcessed(lotNo))
                {
                    MessageBox.Show(
                        $"Lot No '{lotNo}' already exists. Duplicate batch not allowed.",
                        "Duplicate Lot",
                        MessageBoxButtons.OK,
                        MessageBoxIcon.Warning
                    );
                    return;
                }

                Cursor = Cursors.WaitCursor;

                Stopwatch sw = Stopwatch.StartNew();

                DataTable dt = GenerateBulkData();
                BulkInsert(dt);

                sw.Stop();

                Cursor = Cursors.Default;

                MessageBox.Show(
                    $"Batch Completed Successfully\n\n" +
                    $"Lot No       : {lotNo}\n" +
                    $"Records      : {dt.Rows.Count}\n" +
                    $"Time Taken   : {sw.Elapsed}",
                    "Success",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Information
                );
            }
            catch (Exception ex)
            {
                Log.Msg($"'{username}' Faced an issues during loading data from database " + ex.Message);

                MessageBox.Show(
                    "An error occurred while processing data.\nPlease check logs.",
                    "Error",
                    MessageBoxButtons.OK,
                    MessageBoxIcon.Error
                );
            }
            finally
            {
                Cursor = Cursors.Default;
            }
        }

        private void cb_product_label_SelectedIndexChanged(object sender, EventArgs e)
        {
            // Clear existing items
            cb_po_label.Items.Clear();
            cb_po_label.Items.Add("--Please Select--");
            // Make sure a valid product and customer is selected
            if (cb_product_label.SelectedIndex <= 0 || cb_cust_label.SelectedIndex <= 0)
            {
                cb_po_label.SelectedIndex = 0;
                return;
            }
            string selectedProduct = cb_product_label.SelectedValue.ToString();
            string selectedCustomer = cb_cust_label.SelectedValue.ToString();
            DataTable dt = GetCustomerProductData(selectedCustomer, selectedProduct);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];

                bool IsValidQty(object value)
                {
                    return value != DBNull.Value && Convert.ToDecimal(value) > 0;
                }
                if (IsValidQty(row["Reel_Qty"]) && IsValidQty(row["Inner_Box_Qty"]))
                    cb_po_label.Items.Add("Inner VS Card");
                if (IsValidQty(row["Inner_Box_Qty"]) && IsValidQty(row["Outer_Box_Qty"]))
                    cb_po_label.Items.Add("Outter VS Inner");
                if (IsValidQty(row["Pallet_Box_Qty"]) && IsValidQty(row["Outer_Box_Qty"]))
                    cb_po_label.Items.Add("Pellet VS Outter");

            }
            cb_po_label.SelectedIndex = 0;
        }

        // Example function to fetch data
        private DataTable GetCustomerProductData(string customer, string product)
        {
            DataTable dt = new DataTable();

            string query = "SELECT * FROM ScratchCard_Scanning_cust_master WHERE Customer = @customer AND Product = @product";

            using (SqlConnection conn = new SqlConnection(ConString))
            using (SqlCommand cmd = new SqlCommand(query, conn))
            {
                cmd.Parameters.AddWithValue("@customer", customer);
                cmd.Parameters.AddWithValue("@product", product);
                using (SqlDataAdapter da = new SqlDataAdapter(cmd))
                {
                    da.Fill(dt);
                }
            }

            return dt;
        }

        private void comboBox5_SelectedIndexChanged(object sender, EventArgs e)
        {
            string selectedProduct = comboBox5.SelectedValue?.ToString() ?? string.Empty;
            string selectedCustomer = comboBox4.SelectedValue?.ToString() ?? string.Empty;

            DataTable dt = GetCustomerProductData(selectedCustomer, selectedProduct);

            if (dt.Rows.Count > 0)
            {
                DataRow row = dt.Rows[0];

                textBox1.Text = row["Pallet_Box_Qty"] != DBNull.Value ? row["Pallet_Box_Qty"].ToString() : string.Empty;
                textBox2.Text = row["Inner_Box_Qty"] != DBNull.Value ? row["Inner_Box_Qty"].ToString() : string.Empty;
                textBox3.Text = row["Reel_Qty"] != DBNull.Value ? row["Reel_Qty"].ToString() : string.Empty;
                comboBox6.Text = row["ICCID_Type"] != DBNull.Value ? row["ICCID_Type"].ToString() : string.Empty;
                comboBox7.Text = row["Card_Form_Factor"] != DBNull.Value ? row["Card_Form_Factor"].ToString() : string.Empty;
                textBox6.Text = row["Outer_Box_Qty"] != DBNull.Value ? row["Outer_Box_Qty"].ToString() : string.Empty;
            }
            else
            {
                // Clear all textboxes if no data found
                textBox1.Text = string.Empty;
                textBox2.Text = string.Empty;
                textBox3.Text = string.Empty;
                textBox6.Text = string.Empty;
            }
        }

        private void roundButton1_Click(object sender, EventArgs e)
        {
            groupBox7.Visible = !groupBox7.Visible;
            textBox1.Text = string.Empty;
            textBox2.Text = string.Empty;
            textBox3.Text = string.Empty;
            textBox6.Text = string.Empty;
            comboBox4.SelectedIndex = 0;
            comboBox5.SelectedIndex = 0;
            comboBox6.SelectedIndex = -1;
            comboBox7.SelectedIndex = -1;
        }

        private void btn_edit_cust_Click(object sender, EventArgs e)
        {
            string selectedProduct = comboBox5.SelectedValue?.ToString() ?? string.Empty;
            string selectedCustomer = comboBox4.SelectedValue?.ToString() ?? string.Empty;
            string query = @"
            UPDATE ScratchCard_Scanning_cust_master
            SET
                Card_Form_Factor = @CardFormFactor,
                Reel_Qty        = @ReelQty,
                Inner_Box_Qty   = @InnerQty,
                Outer_Box_Qty   = @OuterQty,
                Pallet_Box_Qty  = @PalletQty,
                ICCID_Type      = @ICCIDType
            WHERE
                Customer = @Customer
                AND Product  = @Product;
            ";

            using (SqlConnection con = new SqlConnection(ConString))
            {
                using (SqlCommand cmd = new SqlCommand(query, con))
                {
                    cmd.Parameters.AddWithValue("@Customer", selectedCustomer);
                    cmd.Parameters.AddWithValue("@Product", selectedProduct);
                    cmd.Parameters.AddWithValue("@CardFormFactor", comboBox7.Text);
                    cmd.Parameters.AddWithValue("@ICCIDType", comboBox6.Text);

                    // Optional numeric handling
                    cmd.Parameters.AddWithValue("@ReelQty",
                        string.IsNullOrWhiteSpace(textBox3.Text) ? (object)DBNull.Value : int.Parse(textBox3.Text));

                    cmd.Parameters.AddWithValue("@InnerQty", int.Parse(textBox2.Text));
                    cmd.Parameters.AddWithValue("@OuterQty", int.Parse(textBox6.Text));

                    cmd.Parameters.AddWithValue("@PalletQty",
                        string.IsNullOrWhiteSpace(textBox1.Text) ? (object)DBNull.Value : int.Parse(textBox1.Text));

                    con.Open();
                    cmd.ExecuteNonQuery();

                    MessageBox.Show("Data Updated Successfully");
                    groupBox7.Visible = false;
                }
            }
        }

        private void comboProduct_SelectedIndexChanged(object sender, EventArgs e)
        {
            if (comboCustomer.SelectedIndex > 0 && comboProduct.SelectedIndex > 0)
            {
                var dtFile = ComboBoxService.GetFiles(comboCustomer.Text, comboProduct.Text);
                ComboBinder.BindCombo(cb_File, dtFile, "File_Name", "--Select File--");
            }
            
        }

        private void label13_Click(object sender, EventArgs e)
        {

        }

        //private void button1_Click(object sender, EventArgs e)
        //{
        //    if (inner_label_list_all.Count > 0)
        //    {
        //        string labels = string.Join(", ", inner_label_list_all);
        //        MessageBox.Show(labels, "Scanned Labels");
        //    }
        //    else
        //    { MessageBox.Show("NO Outter Label Scanned!!!"); }
        //}

        private void groupBox5_Enter(object sender, EventArgs e)
        {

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
                lastPoint = new System.Drawing.Point(e.X, e.Y);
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

    }
}
