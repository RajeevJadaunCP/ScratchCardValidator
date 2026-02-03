using System;
using System.Collections.Generic;
using System.Configuration;
using System.Data.SqlClient;

using System.Data;


namespace ScratchCardValidator.HelperClasses
{
    internal class ComboBoxService
    {
        public static string connectionString = ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString;
        public static DataTable GetCustomers()
        {
            string query = @"SELECT DISTINCT Customer 
                         FROM ScratchCard_Scanning_cust_master 
                         ORDER BY Customer";

            return GetData(query);
        }

        // 2️⃣ Get Products by Customer
        public static DataTable GetProducts(string customer)
        {
            string query = @"SELECT DISTINCT Product 
                         FROM ScratchCard_Scanning_cust_master 
                         WHERE Customer = @Customer
                         ORDER BY Product";

            return GetData(query, new SqlParameter("@Customer", customer));
        }

        // 3️⃣ Get Files by Customer + Product
        public static DataTable GetFiles(string customer, string product)
        {
            string query = @"SELECT DISTINCT File_Name 
                         FROM ScratchCard_Scanning 
                         WHERE Customer = @Customer AND Product = @Product
                         ORDER BY File_Name DESC";

            return GetData(query,
                new SqlParameter("@Customer", customer),
                new SqlParameter("@Product", product));
        }

        // 🔧 Common DB Method
        private static DataTable GetData(string query, params SqlParameter[] parameters)
        {
            DataTable dt = new DataTable();

            using (SqlConnection con = new SqlConnection(connectionString))
            using (SqlCommand cmd = new SqlCommand(query, con))
            {
                if (parameters != null)
                    cmd.Parameters.AddRange(parameters);

                SqlDataAdapter da = new SqlDataAdapter(cmd);
                da.Fill(dt);
            }

            return dt;
        }
    }
}
