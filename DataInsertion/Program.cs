using System.Data;
using Microsoft.Data.SqlClient;
using OfficeOpenXml;
using Microsoft.Extensions.Configuration;

class Program
{
    static void Main(string[] args)
    {
        // ✅ MUST be first line before any ExcelPackage usage
        ExcelPackage.License.SetNonCommercialPersonal("Vmax");


        string excelPath = @"C:\Data\SampleData.xlsx";
        string sheetName = "Sheet1";
        string tableName = "EmployeeDetails";

        var config = new ConfigurationBuilder()
            .AddJsonFile("appsettings.json")
            .Build();

        string connectionString = config.GetConnectionString("DefaultConnection");

        DataTable excelData = ReadExcelToDataTable(excelPath, sheetName);

        InsertDataGeneric(excelData, tableName, connectionString);

        Console.WriteLine($"Data inserted successfully Table Name : {tableName} , sheetName : {sheetName}.");
    }


    // -------------------- READ EXCEL --------------------
    static DataTable ReadExcelToDataTable(string filePath, string sheetName)
    {
        var table = new DataTable();

        using var package = new ExcelPackage(new FileInfo(filePath));
        var worksheet = package.Workbook.Worksheets[sheetName];

        int colCount = worksheet.Dimension.Columns;
        int rowCount = worksheet.Dimension.Rows;

        // Headers
        for (int col = 1; col <= colCount; col++)
            table.Columns.Add(worksheet.Cells[1, col].Text);

        // Rows
        for (int row = 2; row <= rowCount; row++)
        {
            var dataRow = table.NewRow();
            for (int col = 1; col <= colCount; col++)
                dataRow[col - 1] = worksheet.Cells[row, col].Text;

            table.Rows.Add(dataRow);
        }

        return table;
    }

    // -------------------- GENERIC INSERT --------------------
    static void InsertDataGeneric(
        DataTable table,
        string tableName,
        string connectionString)
    {
        using var connection = new SqlConnection(connectionString);
        connection.Open();

        foreach (DataRow row in table.Rows)
        {
            var columnNames = string.Join(",", table.Columns.Cast<DataColumn>().Select(c => c.ColumnName));
            var paramNames = string.Join(",", table.Columns.Cast<DataColumn>().Select(c => "@" + c.ColumnName));

            string query = $"INSERT INTO {tableName} ({columnNames}) VALUES ({paramNames})";

            using var command = new SqlCommand(query, connection);

            foreach (DataColumn column in table.Columns)
            {
                command.Parameters.AddWithValue("@" + column.ColumnName, row[column] ?? DBNull.Value);
            }

            command.ExecuteNonQuery();
        }
    }
}
