// Title: Load an Excel template and bind a DataTable as a custom data source for smart markers with Aspose.Cells for .NET (C#)
// Common Searches: C# how to assign a DataTable to WorkbookDesigner for smart markers in Aspose.Cells | Aspose.Cells load existing Excel template and process smart markers using a DataTable source | set custom data source for smart markers in .NET using WorkbookDesigner.SetDataSource | populate smart markers from a DataTable in an Excel file with Aspose.Cells C# example | create Excel template with smart markers and fill it with DataTable data using Aspose.Cells
// Tags: WorkbookDesigner SetDataSource DataTable | smart markers custom data source Aspose.Cells | load Excel template for smart marker processing | process smart markers C# Aspose.Cells | populate smart markers from DataTable

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerDemo
{
    // The example creates an Excel template containing smart markers, loads it with Aspose.Cells, builds a DataTable of employee data, binds the table to the workbook using WorkbookDesigner.SetDataSource (named "Employees"), processes the smart markers, and saves the populated result workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the template and the result files
            string templatePath = Path.Combine(Environment.CurrentDirectory, "SmartMarkerTemplate.xlsx");
            string resultPath = Path.Combine(Environment.CurrentDirectory, "SmartMarkerResult.xlsx");

            try
            {
                // ------------------------------------------------------------
                // 1. Create a simple template workbook with smart markers
                // ------------------------------------------------------------
                CreateTemplateWorkbook(templatePath);

                Console.WriteLine($"Template workbook created at: {templatePath}");

                // ------------------------------------------------------------
                // 2. Load the template workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(templatePath);
                Console.WriteLine("Template workbook loaded successfully.");

                // ------------------------------------------------------------
                // 3. Prepare a DataTable that will be used as the custom data source
                // ------------------------------------------------------------
                DataTable employeeTable = GetEmployeeDataTable();
                Console.WriteLine("DataTable prepared with sample data.");

                // ------------------------------------------------------------
                // 4. Bind the DataTable to the workbook using WorkbookDesigner
                // ------------------------------------------------------------
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // You can bind the table with a name (e.g., "Employees") or directly.
                // Here we bind with a name to illustrate custom data source usage.
                designer.SetDataSource("Employees", employeeTable);
                Console.WriteLine("Data source assigned to WorkbookDesigner.");

                // ------------------------------------------------------------
                // 5. Process smart markers
                // ------------------------------------------------------------
                designer.Process();
                Console.WriteLine("Smart markers processed.");

                // ------------------------------------------------------------
                // 6. Save the result workbook
                // ------------------------------------------------------------
                workbook.Save(resultPath, SaveFormat.Xlsx);
                Console.WriteLine($"Result workbook saved at: {resultPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path where the template will be saved.</param>
        private static void CreateTemplateWorkbook(string filePath)
        {
            // Create a new workbook with a single worksheet
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Add header row
            ws.Cells["A1"].PutValue("Name");
            ws.Cells["B1"].PutValue("Age");
            ws.Cells["C1"].PutValue("HireDate");

            // Add smart markers starting from row 2.
            // The syntax "&=Employees.ColumnName" tells Aspose.Cells to fill data from the "Employees" data source.
            ws.Cells["A2"].PutValue("&=Employees.Name");
            ws.Cells["B2"].PutValue("&=Employees.Age");
            ws.Cells["C2"].PutValue("&=Employees.HireDate");

            // Save the template
            wb.Save(filePath, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Generates a DataTable named "Employees" with sample data.
        /// </summary>
        /// <returns>Populated DataTable.</returns>
        private static DataTable GetEmployeeDataTable()
        {
            DataTable dt = new DataTable("Employees");
            dt.Columns.Add("Name", typeof(string));
            dt.Columns.Add("Age", typeof(int));
            dt.Columns.Add("HireDate", typeof(DateTime));

            dt.Rows.Add("John Doe", 30, new DateTime(2015, 3, 12));
            dt.Rows.Add("Jane Smith", 27, new DateTime(2018, 7, 23));
            dt.Rows.Add("Bob Johnson", 45, new DateTime(2010, 11, 5));

            return dt;
        }
    }
}
