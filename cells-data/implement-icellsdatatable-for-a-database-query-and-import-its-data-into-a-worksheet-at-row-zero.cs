// Title: How to import an ADO.NET DataTable into the first row of an Aspose.Cells worksheet using C#
// Common Searches: C# Aspose.Cells import DataTable starting at row 0 with column headers | How to use ImportTableOptions to show field names when importing a DataTable in Aspose.Cells | Export ADO.NET DataTable to Excel file with auto‑fit columns using Aspose.Cells | Save DataTable as XLSX with Aspose.Cells Workbook in C# | Example of importing database query results into Aspose.Cells worksheet
// Tags: ImportData with DataTable in Aspose.Cells | ImportTableOptions show field names C# | auto‑fit columns after DataTable import Aspose.Cells | save workbook to XLSX using Aspose.Cells C# | populate worksheet from ADO.NET DataTable Aspose.Cells

using System;
using System.Data;
using Aspose.Cells;

namespace AsposeCellsICellsDataTableDemo
{
    // The example creates an ADO.NET DataTable with employee data, then uses Aspose.Cells Workbook and Worksheet objects to import the table into the worksheet starting at cell A1 (row 0, column 0) with column headers displayed via ImportTableOptions, auto‑fits the columns, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "DatabaseImportDemo.xlsx";

            try
            {
                // 1. Create a DataTable and populate it with sample data
                DataTable dt = new DataTable("Employees");
                dt.Columns.Add("EmployeeID", typeof(int));
                dt.Columns.Add("FirstName", typeof(string));
                dt.Columns.Add("LastName", typeof(string));
                dt.Columns.Add("Age", typeof(int));
                dt.Columns.Add("Salary", typeof(double));

                dt.Rows.Add(1, "John",   "Doe",       30, 60000);
                dt.Rows.Add(2, "Jane",   "Smith",     28, 65000);
                dt.Rows.Add(3, "Bob",    "Johnson",   45, 72000);
                dt.Rows.Add(4, "Alice",  "Williams",  35, 58000);

                // 2. Create a new workbook
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 3. Import the DataTable directly (no custom ICellsDataTable needed)
                ImportTableOptions importOptions = new ImportTableOptions
                {
                    IsFieldNameShown = true // show column headers
                };

                int importedRows = sheet.Cells.ImportData(dt, 0, 0, importOptions);
                Console.WriteLine($"Imported {importedRows} rows (including header) into worksheet \"{sheet.Name}\".");

                // 4. Auto‑fit columns for better readability
                sheet.AutoFitColumns();

                // 5. Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the import process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
