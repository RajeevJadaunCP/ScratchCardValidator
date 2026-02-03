using ScratchCardValidator.HelperClasses;
using System.Data;
using System.Windows.Forms;

public static class ComboBinder
{
    public static void LoadCustomerProductFile(
        ComboBox cbCustomer,
        ComboBox cbProduct,
        ComboBox cbFile
    )
    {
        // Load Customers
        var dtCustomer = ComboBoxService.GetCustomers();
        BindCombo(cbCustomer, dtCustomer, "Customer", "--Select Customer--");

        // Initialize Product & File with default text
        InitializeEmptyCombo(cbProduct, "--Select Product--");
        InitializeEmptyCombo(cbFile, "--Select File--");

        // Customer Changed
        cbCustomer.SelectedIndexChanged += (s, e) =>
        {
            if (cbCustomer.SelectedIndex <= 0)
            {
                InitializeEmptyCombo(cbProduct, "--Select Product--");
                InitializeEmptyCombo(cbFile, "--Select File--");
                return;
            }

            string customer = cbCustomer.Text;

            var dtProduct = ComboBoxService.GetProducts(customer);
            BindCombo(cbProduct, dtProduct, "Product", "--Select Product--");

            InitializeEmptyCombo(cbFile, "--Select File--");

            // ✅ Focus on Product after Customer selection
            cbProduct.Focus();
        };

        // Product Changed
        cbProduct.SelectedIndexChanged += (s, e) =>
        {
            if (cbProduct.SelectedIndex <= 0)
            {
                InitializeEmptyCombo(cbFile, "--Select File--");
                return;
            }

            string customer = cbCustomer.Text;
            string product = cbProduct.Text;

            var dtFile = ComboBoxService.GetFiles(customer, product);
            BindCombo(cbFile, dtFile, "File_Name", "--Select File--");

            // ✅ Focus on File after Product selection
            cbFile.Focus();
        };
    }
    public static void LoadCustomerProduct(
    ComboBox cbCustomer,
    ComboBox cbProduct
)
    {
        // Load Customers
        var dtCustomer = ComboBoxService.GetCustomers();
        BindCombo(cbCustomer, dtCustomer, "Customer", "--Select Customer--");

        // Initialize Product with default text
        InitializeEmptyCombo(cbProduct, "--Select Product--");

        // Customer Changed
        cbCustomer.SelectedIndexChanged += (s, e) =>
        {
            if (cbCustomer.SelectedIndex <= 0)
            {
                InitializeEmptyCombo(cbProduct, "--Select Product--");
                return;
            }

            string customer = cbCustomer.Text;

            var dtProduct = ComboBoxService.GetProducts(customer);
            BindCombo(cbProduct, dtProduct, "Product", "--Select Product--");

            // ✅ Focus on Product after Customer selection
            cbProduct.Focus();
        };
    }


    public static void BindCombo(ComboBox combo, DataTable dt, string col, string defaultText)
    {
        DataRow row = dt.NewRow();
        row[col] = defaultText;
        dt.Rows.InsertAt(row, 0);

        combo.DataSource = dt;
        combo.DisplayMember = col;
        combo.ValueMember = col;
        combo.SelectedIndex = 0;
    }

    private static void InitializeEmptyCombo(ComboBox combo, string defaultText)
    {
        DataTable dt = new DataTable();
        dt.Columns.Add("Name");
        dt.Rows.Add(defaultText);

        combo.DataSource = dt;
        combo.DisplayMember = "Name";
        combo.ValueMember = "Name";
        combo.SelectedIndex = 0;
    }
}
