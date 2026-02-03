//using DocumentFormat.OpenXml.Bibliography;
////using DocumentFormat.OpenXml.Drawing;
//using DocumentFormat.OpenXml.Drawing.Charts;
//using DocumentFormat.OpenXml.Drawing.Diagrams;
//using DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
//using ScratchCardValidator.FORMS;
using DocumentFormat.OpenXml.Bibliography;
using DocumentFormat.OpenXml.Office.Word;
using DocumentFormat.OpenXml.Office2016.Drawing.ChartDrawing;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.Configuration;
using System.Data;
using System.Data.OleDb;
using System.Data.SqlClient;
using System.IO;
using System.Windows.Forms;
using DataTable = System.Data.DataTable;

namespace ScratchCardValidator.HelperClasses
{
    internal class Database
    {
        public class CountResult
        {
            public string PO { get; set; }
            public int Total_Inner { get; set; }
            public int Total_Inner_Pending { get; set; }
            public int Total_Inner_OK { get; set; }

            public int Total_Outter { get; set; }
            public int Total_Outter_Pending { get; set; }
            public int Total_Outter_OK{ get; set; }

            public int Total_Pellet { get; set; }
            public int Total_Pellet_Pending { get; set; }
            public int Total_Pellet_OK { get; set; }

            public string ICCID { get; set; }
            public string BoxNo { get; set; }
        }


        //public class Iccid_cross_check
        //{
        //    public  string iccic_list { get; set; }
       
           
        //}
        public class LoginMaster
		{
			public int Id { get; set; }
			public string Username { get; set; }
			public string Password { get; set; }
			public int RoleID { get; set; }
			public int IsActive { get; set; }
			public int IsFirstTimeLogin { get; set; }
			public DateTime? LastPasswordChangeDate { get; set; }
		}
		//public static string connectionString = EncryptionDecryption.DecryptString(ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString,"XCgMNAvzSA3q+OkIEDf+8Q==");
		public static string connectionString = ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString;


		public static LoginMaster GetUser(string username)
		{
			LoginMaster master = new LoginMaster();
			using (SqlConnection con = new SqlConnection(connectionString))
			{
				string proname = $"Select * From [ScratchCard_Scanning_login] Where [Username]='{username}'";
				con.Open();
				using (SqlCommand cmd = new SqlCommand(proname, con))
				{
					cmd.CommandType = CommandType.Text;
					cmd.ExecuteNonQuery();
					using (SqlDataReader reader = cmd.ExecuteReader())
					{
						if (reader.Read())
						{
							master.Id = Convert.ToInt32(reader["ID"]);
							master.Username = reader["Username"].ToString().Trim();
							master.Password = reader["Password"].ToString().Trim();
							master.RoleID = Convert.ToInt32(reader["Role"]);
							master.IsActive = Convert.ToInt32(reader["IsActive"]);
							master.IsFirstTimeLogin = Convert.ToInt32(reader["IsFirstTimeLogin"]);
							master.LastPasswordChangeDate = reader["LastPasswordChangeDate"] == DBNull.Value ? DateTime.MinValue : Convert.ToDateTime(reader["LastPasswordChangeDate"]);
						}
					}
				}
			}
			return master;
		}

		public static bool UpdateIsActiveFlag(int userId)

		{

			using (SqlConnection con = new SqlConnection(connectionString))

			{

				string query = "UPDATE ScratchCard_Scanning_login SET IsActive = 0 WHERE ID = @UserId";

				con.Open();

				using (SqlCommand cmd = new SqlCommand(query, con))

				{

					cmd.CommandType = CommandType.Text;

					cmd.Parameters.AddWithValue("@UserId", userId);

					int rowsAffected = cmd.ExecuteNonQuery();

					return rowsAffected == 1;

				}

			}

		}

        public static int Updateinner_box(string scan_type, string iccid, string filename, string uname)

        {
            int result = 0;
            using (SqlConnection connection_sql = new SqlConnection(connectionString))
            {
                connection_sql.Open();

                // ✅ Build query dynamically with column names safely interpolated
                string qry = $@"
            UPDATE ScratchCard_Scanning
            SET [Inner_Box_IsOK] = 'True',
                [ScannedBy] = @uname,
                [DateTime] = GETDATE()
            WHERE [Inner_Box_No] IN (
                SELECT [Inner_Box_No]
                FROM ScratchCard_Scanning
                WHERE ICCID = @iccid
            )
            AND [File_Name] = @filenameand [Inner_Box_IsOK] is null " ;

                using (SqlCommand sqlCmd1 = new SqlCommand(qry, connection_sql))
                {
                    sqlCmd1.Parameters.AddWithValue("@iccid", iccid);
                    sqlCmd1.Parameters.AddWithValue("@filename", filename);
                    sqlCmd1.Parameters.AddWithValue("@uname", uname);

                    try
                    {
                        result = sqlCmd1.ExecuteNonQuery();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Error Occurred in Database Update_Match_Status_box: " + ex.Message);
                        result = -1;
                    }
                    finally
                    {
                        connection_sql.Close();
                    }
                }

            }
            return result;
        }


        public static string insert_into_database(string file, string po,string user)
        {
            string error = "";
            DataTable dataTable = new DataTable();
            for (int j = 1; j <= 21; j++)
            {
                string colname = "Column" + j;
                dataTable.Columns.Add(colname);
            }
            dataTable.Columns.Add("Filename");
            dataTable.Columns.Add("PO");
            dataTable.Columns.Add("user");
            dataTable.Columns.Add("date");
            dataTable.Columns.Add("Flag");
            using (StreamReader reader = new StreamReader(file))
            {
                for (int i = 0; i < 4; i++)
                {
                    reader.ReadLine();
                }
                while (!reader.EndOfStream)
                {
                    string line = reader.ReadLine();
                    string[] parts = line.Split(';');
                    DataRow newRow = dataTable.NewRow();
                    for (int j = 1; j <= parts.Length; j++)
                    {
                        string colname = "column" + j;
                        newRow[colname] = parts[j - 1];
                    }
                    newRow["Filename"] = Path.GetFileName(file);
                    newRow["PO"] = po;
                    newRow["user"] = user;
                    newRow["date"] = DateTime.Now.ToString("dd-MM-yyyy");
                    newRow["Flag"] = 0;
                    dataTable.Rows.Add(newRow);
                }
            }
            try
            {
                using (SqlConnection connection = new SqlConnection(connectionString))
                {
                    connection.Open();
                    using (SqlBulkCopy bulkCopy = new SqlBulkCopy(connection))
                    {
                        bulkCopy.DestinationTableName = "[WBOIT_DATA]";
                        bulkCopy.ColumnMappings.Add("column1", "column1");
                        bulkCopy.ColumnMappings.Add("column2", "column2");
                        bulkCopy.ColumnMappings.Add("column3", "column3");
                        bulkCopy.ColumnMappings.Add("column4", "ICICID");
                        bulkCopy.ColumnMappings.Add("column5", "column5");
                        bulkCopy.ColumnMappings.Add("column6", "column6");
                        bulkCopy.ColumnMappings.Add("column7", "column7");
                        bulkCopy.ColumnMappings.Add("column8", "column8");
                        bulkCopy.ColumnMappings.Add("column9", "column9");
                        bulkCopy.ColumnMappings.Add("column10", "column10");
                        bulkCopy.ColumnMappings.Add("column11", "column11");
                        bulkCopy.ColumnMappings.Add("column12", "column12");
                        bulkCopy.ColumnMappings.Add("column13", "column13");
                        bulkCopy.ColumnMappings.Add("column14", "column14");
                        bulkCopy.ColumnMappings.Add("column15", "column15");
                        bulkCopy.ColumnMappings.Add("column16", "column16");
                        bulkCopy.ColumnMappings.Add("column17", "column17");
                        bulkCopy.ColumnMappings.Add("column18", "column18");
                        bulkCopy.ColumnMappings.Add("column19", "column19");
                        bulkCopy.ColumnMappings.Add("column20", "column20");
                        bulkCopy.ColumnMappings.Add("column20", "Column21");
                        bulkCopy.ColumnMappings.Add("Filename", "Filename");
                        bulkCopy.ColumnMappings.Add("user", "UploadedBy");
                        bulkCopy.ColumnMappings.Add("PO", "PO");
                        bulkCopy.ColumnMappings.Add("date", "UploadDateTime");
                        bulkCopy.ColumnMappings.Add("Flag", "Flag");
                        bulkCopy.WriteToServer(dataTable);
                    }
                }
            }
            catch(Exception ex)
            {
                error = ex.Message;
            }
            return error;
        }
        public static void delete_records(string po, string file)
        {
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();

                string query = @"    WHILE 1=1
                                    BEGIN
                                        DELETE TOP (10000)
                                        FROM ScratchCard_Scanning
                                        WHERE File_Name = @file;

                                        IF @@ROWCOUNT = 0 BREAK;
                                    END";

                using (SqlCommand command = new SqlCommand(query, connection))
                {
                    command.Parameters.AddWithValue("@file", file);
                    command.CommandTimeout = 0; // no timeout

                    int rowsAffected = command.ExecuteNonQuery();

                    if (rowsAffected > 0) { MessageBox.Show(rowsAffected + " data deleted successfully."); } else { MessageBox.Show("No data deleted."); }
                }
            }




        }

        public static DataTable getdetails(string icid,string pro,string user,string po)
        {
            string qry = "";
            if(pro.ToLower()=="normal" || pro.ToLower() == "iot")
            {
                qry = $@"SELECT 
                        CASE WHEN column1 % 500 = 0 THEN 500 ELSE column1 % 500 END as Position,
                        CAST(OBN AS VARCHAR(50)) + '/' + CAST(OBN_MAX AS VARCHAR(50)) as IBN,
	                    CAST(Pellet AS VARCHAR(50)) + '/' + CAST(Pellet_MAX AS VARCHAR(50)) as OBN
                        FROM [WBOIT_DATA]
                        WHERE ICICID = '{icid}' and PO='{po}'; UPDATE [WBOIT_DATA] SET FLAG=1,ScannedCount=ISNULL(ScannedCount,0)+1,ScannedBy='{user}',ScannedDateTime='{DateTime.Now.ToString("dd-MM-yyyy")}' WHERE ICICID = '{icid}' and PO='{po}';";
                
            }
            else
            {
                qry = $@"SELECT 
                        CASE WHEN column1 % 100 = 0 THEN 100 ELSE column1 % 100 END as Position,
                        CAST(IBN AS VARCHAR(50)) + '/' + CAST(IBN_MAX AS VARCHAR(50)) as IBN,
                        CAST(OBN AS VARCHAR(50)) + '/' + CAST(OBN_MAX AS VARCHAR(50)) as OBN,
                        CAST(Pellet AS VARCHAR(50)) + '/' + CAST(Pellet_MAX AS VARCHAR(50)) as Pellet
                        FROM [WBOIT_DATA]
                        WHERE ICICID = '{icid}' and PO='{po}';  UPDATE [WBOIT_DATA] SET FLAG=1,ScannedCount=ISNULL(ScannedCount,0)+1,ScannedBy='{user}',ScannedDateTime='{DateTime.Now.ToString("dd-MM-yyyy")}' WHERE ICICID = '{icid}' and PO='{po}';";
            }
            DataTable dt = new DataTable();
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                using (SqlCommand command = new SqlCommand(qry, connection))
                {
                    command.CommandType = CommandType.Text;
                    using(SqlDataAdapter adapter = new SqlDataAdapter(command))
                    {
                        adapter.Fill(dt);
                    }

                }
            }
            return dt;
        }

        public static string sql_data_value(string query_sql, string data_name)
        {
            string sql_data_val = "";
            //string connectionString =  EncryptionandDecryption.DecryptString(ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString);

            //string connectionString = EncryptionandDecryption.DecryptString(ConfigurationManager.ConnectionStrings["DefaultConnection"].ConnectionString);
            using (SqlConnection con1 = new SqlConnection(connectionString))
            {

                using (SqlCommand cmd = new SqlCommand(query_sql, con1))
                {
                    try
                    {
                        con1.Open();
                        SqlDataReader myReader = cmd.ExecuteReader();
                        if (myReader.HasRows)
                        {
                            while (myReader.Read())
                                sql_data_val = myReader[data_name].ToString().Trim();
                        }
                        else
                        { sql_data_val = "0"; }

                        //MessageBox.Show(sql_data_val);
                        con1.Close();

                    }
                    catch (Exception exe)
                    {
                        con1.Close();
                        MessageBox.Show(exe.Message);
                    }
                }



            }
            return sql_data_val;
        }

        public static bool DupCheck(string icid, string po)
        {
            string qry = "SELECT ScannedCount FROM WBOIT_DATA WHERE ICICID = @icid AND PO = @po";

            DataTable dt = new DataTable();
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                using (SqlCommand command = new SqlCommand(qry, connection))
                {
                    // Using parameters to prevent SQL injection
                    command.Parameters.AddWithValue("@icid", icid);
                    command.Parameters.AddWithValue("@po", po);

                    command.CommandType = CommandType.Text;
                    using (SqlDataAdapter adapter = new SqlDataAdapter(command))
                    {
                        adapter.Fill(dt);
                    }
                }
            }

            // Check if ScannedCount is not null
            if (dt.Rows.Count > 0 && dt.Rows[0]["ScannedCount"] != DBNull.Value)
            {
                return true; // ScannedCount is not null
            }
            return false; // ScannedCount is null or no rows found
        }

        public static List<string> getICICIDS(string icid)
        {
            List<string> list = new List<string>();
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                using (SqlCommand command = new SqlCommand("GetICICIDData_scan", connection))
                {
                    command.CommandType = CommandType.StoredProcedure;
                    command.Parameters.AddWithValue("@InputICICID", icid);
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            list.Add(reader.GetString(0));
                        }
                    }
                }
            }
            return list;
        }


   
        public static int Update_Match_Status_box(string scan_type, string iccid, string filename, string uname,int reelqty)
        {
            int result = 0;
            string column_name = "", column_name_no = "",systemname = "",scanned_by="",scannedtime = "";
            string qry = "";
            // ✅ Determine columns based on scan type
            switch (scan_type)
            {
                case "Inner VS Card":
                    column_name = "Inner_Box_IsOK";
                    column_name_no = "Sr.No";
                    systemname = "Inner_Box_System_Name";
                    scanned_by = "Inner_Box_ScannedBy";
                    scannedtime = "Inner_Box_ScannedDateTime";
                    break;

                case "Outter VS Inner":
                    column_name = "Outter_Box_IsOK";
                    column_name_no = "Inner_Box_No";
                    systemname = "Outter_Box_System_Name";
                    scanned_by = "Outter_Box_ScannedBy";
                    scannedtime = "Outter_Box_ScannedDateTime";
                    break;

                case "Pellet VS Outter":
                    column_name = "Pellet_Box_IsOK";
                    column_name_no = "Outter_Box_No";
                    systemname = "Pellet_Box_System_Name";
                    scanned_by = "Pellet_Box_ScannedBy";
                    scannedtime = "Pellet_Box_ScannedDateTime";
                    break;

                default:
                    throw new ArgumentException("Invalid scan type provided.");
            }

            using (SqlConnection connection_sql = new SqlConnection(connectionString))
            {
                connection_sql.Open();
                qry = $@"
            
IF (@reelqty > 0)
BEGIN
    UPDATE ScratchCard_Scanning
    SET [{column_name}]   = 'True',
        [{scanned_by}]    = @uname,
        [{systemname}]    = @systemname,
        [{scannedtime}]  = GETDATE()
    WHERE [{column_name_no}] >=(
		SELECT [{column_name_no}]
		FROM ScratchCard_Scanning
		WHERE ICCID = @iccid
	)
AND 
[{column_name_no}] <=(
		SELECT [{column_name_no}]+@reelqty
		FROM ScratchCard_Scanning
		WHERE ICCID = @iccid)
      AND [File_Name] = @filename;
END
ELSE
BEGIN
		UPDATE ScratchCard_Scanning
	SET [{column_name}] = 'True',
		[{scanned_by}] = @uname,
	   [{systemname}] = @systemname,
		[{scannedtime}] = GETDATE()
	WHERE [{column_name_no}] IN (
		SELECT [{column_name_no}]
		FROM ScratchCard_Scanning
		WHERE ICCID = @iccid
	)
	AND [File_Name] = @filename

END
";
                // ✅ Build query dynamically with column names safely interpolated


                using (SqlCommand sqlCmd1 = new SqlCommand(qry, connection_sql))
                {
                    sqlCmd1.Parameters.AddWithValue("@iccid", iccid);
                    sqlCmd1.Parameters.AddWithValue("@filename", filename);
                    sqlCmd1.Parameters.AddWithValue("@uname", uname);
                    sqlCmd1.Parameters.AddWithValue("@reelqty", reelqty);
                    sqlCmd1.Parameters.AddWithValue("@systemname", Environment.MachineName);

                    try
                    {
                        result = sqlCmd1.ExecuteNonQuery();
                    }
                    catch (Exception ex)
                    {
                        MessageBox.Show("Error Occurred in Database Update_Match_Status_box: " + ex.Message);
                        result = -1;
                    }
                    finally
                    {
                        connection_sql.Close();
                    }
                }
            }

            return result;
        }



  


        public static List<CountResult> outter_iccid_list(string filename_selected, string check_value, int innerqty, int outterqty, int pelletqty)
        {
            var results = new List<CountResult>();
            string query = "";

            switch (check_value)
            {
                case "Inner VS Card":
                    query = @"SELECT ICCID 
                      FROM ScratchCard_Scanning 
                      WHERE File_Name = @filename 
                      AND (@innerqty > 0 AND (sequence_no - 1) % @innerqty = 0)";
                    break;

                case "Outter VS Inner":
                    query = @"SELECT ICCID 
                      FROM ScratchCard_Scanning 
                      WHERE File_Name = @filename 
                      AND (@outterqty > 0 AND (sequence_no - 1) % @outterqty = 0)";
                    break;

                case "Pellet VS Outter":
                    query = @"SELECT ICCID 
                      FROM ScratchCard_Scanning 
                      WHERE File_Name = @filename 
                      AND (@pelletqty > 0 AND (sequence_no - 1) % @pelletqty = 0)";
                    break;

                default:
                    return results; // no valid condition
            }

            using (SqlConnection connection = new SqlConnection(connectionString))
            using (SqlCommand command = new SqlCommand(query, connection))
            {
                command.Parameters.AddWithValue("@filename", filename_selected);
                command.Parameters.AddWithValue("@innerqty", innerqty);
                command.Parameters.AddWithValue("@outterqty", outterqty);
                command.Parameters.AddWithValue("@pelletqty", pelletqty);

                try
                {
                    connection.Open();

                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            results.Add(new CountResult
                            {
                                ICCID = reader["ICCID"].ToString()
                            });
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show("Error: " + ex.Message);
                }
            }

            return results;
        }



        //public static List<CountResult> outter_iccid_list(string filename_selected, string check_value, int innerqty, int outterqty, int pelletqty)
        //{
        //    var results = new List<CountResult>();
        //    string query = "";

        //    switch (check_value)
        //    {
        //        case "Inner VS Card":
        //            query = @"       SELECT ICCID FROM ScratchCard_Scanning WHERE [File_Name] = @filename_selected and (sequence_no -1)%innerqty = 0   ";
                                                                                                                             
        //            break;                                                                                                   
                                                                                                                             
        //        case "Outter VS Inner":                                                                                      
        //            query = @"       SELECT ICCID FROM ScratchCard_Scanning WHERE [File_Name] = @filename_selected and (sequence_no -1)%outterqty = 0   ";
        //            break;                                                                                                   
                                                                                                                             
        //        case "Pellet VS Outter":                                                                                     
        //            query = @"       SELECT ICCID FROM ScratchCard_Scanning WHERE [File_Name] = @filename_selected and (sequence_no -1)%pelletqty = 0   ";
        //            break;
        //    }

        //    using (SqlConnection connection = new SqlConnection(connectionString))
        //    {
        //        SqlCommand command = new SqlCommand(query, connection);
        //        command.Parameters.AddWithValue("@filename_selected", filename_selected);
      

        //        try
        //        {
        //            connection.Open();
        //            using (SqlDataReader reader = command.ExecuteReader())
        //            {
        //                while (reader.Read())
        //                {
        //                    results.Add(new CountResult
        //                    {
        //                        ICCID = reader["ICCID"].ToString(),
                             
        //                    });
        //                }
        //            }
        //        }
        //        catch (Exception ex)
        //        {
        //            MessageBox.Show($"Error: {ex.Message}");
        //        }
        //    }

        //    return results;
        //}



        public static List<CountResult> iccid_cross_check_value_true(string filename_selected, string check_value, string outter_iccid, int innerqty, int outterqty, int pelletqty,int reelqty)
        {
            var results = new List<CountResult>();
            string query = "";

            switch (check_value)
            {
                case "Inner VS Card":
                    query = @"
        SELECT ICCID, [Inner_Box_No] AS BoxNo
        FROM (
            SELECT *,
                   ROW_NUMBER() OVER (PARTITION BY [Inner_Box_No] ORDER BY [ICCID]) AS rn
            FROM ScratchCard_Scanning
            WHERE [File_Name] = @filename_selected
              AND [Inner_Box_No] = (
                  SELECT [Inner_Box_No]
                  FROM ScratchCard_Scanning
                  WHERE [File_Name] = @filename_selected
                    AND ICCID = @outter_iccid 
              )
        ) AS t
        WHERE  (rn -1)%@reelqty = 0 and Inner_Box_IsOK = 'True'
        ORDER BY ICCID, [Inner_Box_No]";
                    break;

                case "Outter VS Inner":
                    query = @"
        SELECT ICCID, [Outter_Box_No] AS BoxNo
        FROM (
            SELECT *,
                   ROW_NUMBER() OVER (PARTITION BY [Outter_Box_No] ORDER BY [ICCID]) AS rn
            FROM ScratchCard_Scanning
            WHERE [File_Name] = @filename_selected
              AND [Outter_Box_No] = (
                  SELECT [Outter_Box_No]
                  FROM ScratchCard_Scanning
                  WHERE [File_Name] = @filename_selected
                    AND ICCID = @outter_iccid 
              )
        ) AS t
        WHERE (rn -1)%@innerqty = 0 and Outter_Box_IsOK = 'True'
        ORDER BY ICCID, [Outter_Box_No]";
                    break;

                case "Pellet VS Outter":
                    query = @"
        SELECT ICCID, [Pellet_No] AS BoxNo
        FROM (
            SELECT *,
                   ROW_NUMBER() OVER (PARTITION BY [Pellet_No] ORDER BY [ICCID]) AS rn
            FROM ScratchCard_Scanning
            WHERE [File_Name] = @filename_selected
              AND [Pellet_No] = (
                  SELECT [Pellet_No]
                  FROM ScratchCard_Scanning
                  WHERE [File_Name] = @filename_selected
                    AND ICCID = @outter_iccid 
              )
        ) AS t
        WHERE (rn -1)%@outterqty = 0 and Pellet_Box_IsOK = 'True'
        ORDER BY ICCID, [Pellet_No]";
                    break;
            }

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@filename_selected", filename_selected);
                command.Parameters.AddWithValue("@outter_iccid", outter_iccid);
                command.Parameters.AddWithValue("@innerqty", innerqty);
                command.Parameters.AddWithValue("@outterqty", outterqty);
                command.Parameters.AddWithValue("@reelqty", reelqty);
                
                try
                {
                    connection.Open();
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            results.Add(new CountResult
                            {
                                ICCID = reader["ICCID"].ToString(),
                                BoxNo = reader["BoxNo"].ToString()
                            });
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error: {ex.Message}");
                }
            }

            return results;
        }


        public static List<CountResult> iccid_cross_check_value_isnull(string filename_selected, string check_value, string outter_iccid , int innerqty, int outterqty, int pelletqty ,int reelqty)
        {
            var results = new List<CountResult>();
            string query = "";

            switch (check_value)
            {
                case "Inner VS Card":
                    query = @"
                SELECT ICCID, [Inner_Box_No] AS BoxNo
                FROM (
                    SELECT *,
                           ROW_NUMBER() OVER (PARTITION BY [Inner_Box_No] ORDER BY [ICCID]) AS rn
                    FROM ScratchCard_Scanning
                    WHERE [File_Name] = @filename_selected
                      AND [Inner_Box_No] = (
                          SELECT [Inner_Box_No]
                          FROM ScratchCard_Scanning
                          WHERE [File_Name] = @filename_selected
                            AND ICCID = @outter_iccid 
                      )
                ) AS t
                WHERE  (rn -1)%@reelqty = 0  and Inner_Box_IsOK is null
                ORDER BY ICCID, [Inner_Box_No]";
                    break;

                case "Outter VS Inner":
                    query = @"
                SELECT ICCID, [Outter_Box_No] AS BoxNo
                FROM (
                    SELECT *,
                           ROW_NUMBER() OVER (PARTITION BY [Outter_Box_No] ORDER BY [ICCID]) AS rn
                    FROM ScratchCard_Scanning
                    WHERE [File_Name] = @filename_selected
                      AND [Outter_Box_No] = (
                          SELECT [Outter_Box_No]
                          FROM ScratchCard_Scanning
                          WHERE [File_Name] = @filename_selected
                            AND ICCID = @outter_iccid
                      )
                ) AS t
                WHERE (rn -1)%@innerqty = 0  and Outter_Box_IsOK is null
                ORDER BY ICCID, [Outter_Box_No]";
                    break;

                case "Pellet VS Outter":
                    query = @"
                SELECT ICCID, [Pellet_No] AS BoxNo
                FROM (
                    SELECT *,
                           ROW_NUMBER() OVER (PARTITION BY [Pellet_No] ORDER BY [ICCID]) AS rn
                    FROM ScratchCard_Scanning
                    WHERE [File_Name] = @filename_selected
                      AND [Pellet_No] = (
                          SELECT [Pellet_No]
                          FROM ScratchCard_Scanning
                          WHERE [File_Name] = @filename_selected
                            AND ICCID = @outter_iccid 
                      )
                ) AS t
                WHERE (rn -1)%@outterqty = 0 and Pellet_Box_IsOK is null
                ORDER BY ICCID, [Pellet_No]";
                    break;
            }

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@filename_selected", filename_selected);
                command.Parameters.AddWithValue("@outter_iccid", outter_iccid);
                command.Parameters.AddWithValue("@innerqty", innerqty);
                command.Parameters.AddWithValue("@outterqty", outterqty);
                command.Parameters.AddWithValue("@reelqty", reelqty);
                try
                {
                    connection.Open();
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            results.Add(new CountResult
                            {
                                ICCID = reader["ICCID"].ToString(),
                                BoxNo = reader["BoxNo"].ToString()
                            });
                        }
                    }
                }
                catch (Exception ex)
                {
                    MessageBox.Show($"Error: {ex.Message}");
                }
            }

            return results;
        }


        public static List<CountResult> data_countstatus( string filenameselected)
        {

            var results = new List<CountResult>();

            string query = @"           SELECT 
    -- Inner Box
    (SELECT COUNT(DISTINCT [Inner_Box_No]) 
     FROM ScratchCard_Scanning 
     WHERE File_Name = @filename) AS Total_Inner,

    (SELECT COUNT(DISTINCT [Inner_Box_No]) 
     FROM ScratchCard_Scanning 
     WHERE File_Name = @filename AND Inner_Box_IsOK IS NULL ) AS Total_Inner_Pending,

    ((SELECT COUNT(DISTINCT [Inner_Box_No]) 
      FROM ScratchCard_Scanning 
      WHERE File_Name = @filename) -
     (SELECT COUNT(DISTINCT [Inner_Box_No]) 
      FROM ScratchCard_Scanning 
      WHERE File_Name = @filename AND Inner_Box_IsOK IS NULL )) AS Total_Inner_OK,


    -- Outter Box
    (SELECT COUNT(DISTINCT [Outter_Box_No]) 
     FROM ScratchCard_Scanning 
     WHERE File_Name = @filename) AS Total_Outter,

    (SELECT COUNT(DISTINCT [Outter_Box_No]) 
     FROM ScratchCard_Scanning 
     WHERE File_Name = @filename AND Outter_Box_IsOK IS NULL) AS Total_Outter_Pending,

    ((SELECT COUNT(DISTINCT [Outter_Box_No]) 
      FROM ScratchCard_Scanning 
      WHERE File_Name = @filename) -
     (SELECT COUNT(DISTINCT [Outter_Box_No]) 
      FROM ScratchCard_Scanning 
      WHERE File_Name = @filename AND Outter_Box_IsOK IS NULL)) AS Total_Outter_OK,


    -- Pellet Box
    (SELECT COUNT(DISTINCT [Pellet_No]) 
     FROM ScratchCard_Scanning 
     WHERE File_Name = @filename) AS Total_Pellet,

    (SELECT COUNT(DISTINCT [Pellet_No]) 
     FROM ScratchCard_Scanning 
     WHERE File_Name = @filename AND Pellet_Box_IsOK IS NULL) AS Total_Pellet_Pending,

    ((SELECT COUNT(DISTINCT [Pellet_No]) 
      FROM ScratchCard_Scanning 
      WHERE File_Name = @filename) -
     (SELECT COUNT(DISTINCT [Pellet_No]) 
      FROM ScratchCard_Scanning 
      WHERE File_Name = @filename AND Pellet_Box_IsOK IS NULL)) AS Total_Pellet_OK;

    ";

            //string connectionString = "YourConnectionStringHere"; // Replace with your actual connection string

            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                SqlCommand command = new SqlCommand(query, connection);
                command.Parameters.AddWithValue("@filename", filenameselected); // Add the `po` filter as a parameter

                try
                {
                    connection.Open();
                    using (SqlDataReader reader = command.ExecuteReader())
                    {
                        while (reader.Read())
                        {
                            results.Add(new CountResult
                            {
                                //PO = reader["po"].ToString(),
                                Total_Inner = Convert.ToInt32(reader["Total_Inner"]),
                                Total_Inner_Pending = Convert.ToInt32(reader["Total_Inner_Pending"]),
                                Total_Inner_OK = Convert.ToInt32(reader["Total_Inner_OK"]),

                                 Total_Outter = Convert.ToInt32(reader["Total_Outter"]),
                                Total_Outter_Pending = Convert.ToInt32(reader["Total_Outter_Pending"]),
                                Total_Outter_OK = Convert.ToInt32(reader["Total_Outter_OK"]),

                                 Total_Pellet = Convert.ToInt32(reader["Total_Pellet"]),
                                Total_Pellet_Pending = Convert.ToInt32(reader["Total_Pellet_Pending"]),
                                Total_Pellet_OK = Convert.ToInt32(reader["Total_Pellet_OK"])
                            });
                        }
                    }
                }
                catch (Exception ex)
                {
                    // Handle exceptions as needed
                    MessageBox.Show($"Error: {ex.Message}");
                }
            }

            return results;


        }


     

        public static string getfilename( string po,string outterbox)
        {
            string qry = "", result = "-1";
            qry = $@" select distinct [Filename] from WBOIT_DATA where po = '{po}' and column14 = '{outterbox}'; ";
            DataTable dt = new DataTable();
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                using (SqlCommand command = new SqlCommand(qry, connection))
                {
                    try
                    {
                        SqlDataReader myReader = command.ExecuteReader();
                        while (myReader.Read())
                        {
                            result = myReader["Filename"].ToString();

                        }
                        connection.Close();
                        return result;
                    }
                    catch (Exception e)
                    {
                        connection.Close();
                        // WriteLog.Log("Error Occured in Database GetFileStats " + "Error: " + e.ToString(), logfile);
                        return "-1";
                    }

                }
            }

        }
        public static void AddCustomer(string cust,string pro)
        {
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                using (SqlCommand command = new SqlCommand($"INSERT INTO [dbo].[ScratchCard_Scanning_cust_master] ([Customer],[Product]) VALUES ('{cust}','{pro}')", connection))
                {
                    command.CommandType = CommandType.Text;
                    command.ExecuteNonQuery();
                }
            }
        }

        public static bool CheckCustomer(string cust, string pro)
        {
            using (SqlConnection connection = new SqlConnection(connectionString))
            {
                connection.Open();
                using (SqlCommand command = new SqlCommand("SELECT 1 FROM [dbo].[ScratchCard_Scanning_cust_master] WHERE [Customer] = @cust AND [Product] = @pro", connection))
                {
                    command.CommandType = CommandType.Text;
                    command.Parameters.AddWithValue("@cust", cust);
                    command.Parameters.AddWithValue("@pro", pro);

                    // ExecuteScalar will return null if no rows are found
                    return command.ExecuteScalar() != null;
                }
            }
        }

    }
}

