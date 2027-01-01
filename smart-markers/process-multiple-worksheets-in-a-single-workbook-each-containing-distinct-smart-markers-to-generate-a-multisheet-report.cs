// Title: Generate a multi‑sheet Excel report with sheet‑specific smart markers using Aspose.Cells WorkbookDesigner in C#
// Common Searches: asp.net generate excel file with smart markers on multiple worksheets using Aspose.Cells | c# bind a DataSet to WorkbookDesigner for each sheet's smart markers | how to process smart markers across all sheets in a template workbook Aspose.Cells | create a multi‑sheet report from a template workbook containing different smart markers | Aspose.Cells example for populating several worksheets from separate DataTables
// Tags: process smart markers with WorkbookDesigner | multi-sheet Excel report generation Aspose.Cells | bind DataSet to WorkbookDesigner C# | template workbook with sheet-specific smart markers | populate multiple worksheets from DataTables Aspose.Cells | C# generate Excel report from DataSet using Aspose.Cells

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace MultiSheetSmartMarkerReport
{
    // The sample loads a template workbook that has distinct smart markers on each worksheet, builds a DataSet containing Employees, Products, and Sales tables, assigns the DataSet to a WorkbookDesigner, processes all smart markers across the sheets, and saves the populated multi‑sheet report as an Excel file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the template workbook that contains multiple worksheets.
                // Each worksheet must have its own set of smart markers, e.g.:
                // Sheet1: &=Employees.Name, &=Employees.Age, &=Employees.Department
                // Sheet2: &=Products.Product, &=Products.Price
                // Sheet3: &=Sales.Region, &=Sales.Amount
                string templatePath = "template.xlsx";

                if (!File.Exists(templatePath))
                {
                    Console.WriteLine($"Error: Template file not found at '{Path.GetFullPath(templatePath)}'.");
                    return;
                }

                // Load the template workbook.
                Workbook templateWorkbook = new Workbook(templatePath);

                // Initialize the WorkbookDesigner with the loaded workbook.
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = templateWorkbook
                };

                // ------------------------------------------------------------
                // OPTIONAL: List all smart markers found in the entire workbook.
                // ------------------------------------------------------------
                string[] allSmartMarkers = designer.GetSmartMarkers();
                Console.WriteLine("Smart markers detected in the template:");
                foreach (string marker in allSmartMarkers)
                {
                    Console.WriteLine($"  {marker}");
                }

                // ------------------------------------------------------------
                // Build data sources for each worksheet.
                // ------------------------------------------------------------
                DataSet dataSet = new DataSet();

                // ----- Worksheet 1: Employees -----
                DataTable employees = new DataTable("Employees");
                employees.Columns.Add("Name", typeof(string));
                employees.Columns.Add("Age", typeof(int));
                employees.Columns.Add("Department", typeof(string));

                employees.Rows.Add("Alice", 30, "HR");
                employees.Rows.Add("Bob", 35, "IT");
                employees.Rows.Add("Charlie", 28, "Finance");

                dataSet.Tables.Add(employees);

                // ----- Worksheet 2: Products -----
                DataTable products = new DataTable("Products");
                products.Columns.Add("Product", typeof(string));
                products.Columns.Add("Price", typeof(double));

                products.Rows.Add("Laptop", 1200.0);
                products.Rows.Add("Phone", 800.0);
                products.Rows.Add("Tablet", 450.0);

                dataSet.Tables.Add(products);

                // ----- Worksheet 3: Sales -----
                DataTable sales = new DataTable("Sales");
                sales.Columns.Add("Region", typeof(string));
                sales.Columns.Add("Amount", typeof(double));

                sales.Rows.Add("North", 15000);
                sales.Rows.Add("South", 12000);
                sales.Rows.Add("East", 17000);
                sales.Rows.Add("West", 13000);

                dataSet.Tables.Add(sales);

                // ------------------------------------------------------------
                // Assign the DataSet as the data source for the designer.
                // ------------------------------------------------------------
                designer.SetDataSource(dataSet);

                // Process all smart markers across all worksheets.
                designer.Process();

                // ------------------------------------------------------------
                // Save the generated multi‑sheet report.
                // ------------------------------------------------------------
                string outputPath = "MultiSheetReport.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Report successfully generated: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                // Any exception is reported to the console – no failures are hidden.
                Console.WriteLine("An error occurred while generating the report:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
