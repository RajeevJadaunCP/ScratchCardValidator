using System.Data;
using System.Windows.Forms;

public static class ComboBoxHelper
{
    public static void BindComboBox(ComboBox combo, DataTable dt, string columnName, string defaultText)
    {
        DataRow row = dt.NewRow();
        row[columnName] = defaultText;
        dt.Rows.InsertAt(row, 0);

        combo.DataSource = dt;
        combo.DisplayMember = columnName;
        combo.ValueMember = columnName;
        combo.SelectedIndex = 0;
    }
}
