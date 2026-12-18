// Title: How to assign a DataTable as the data source for WorkbookDesigner and process smart markers in C# with Aspose.Cells
// Common Searches: Aspose.Cells C# assign DataTable to WorkbookDesigner SetDataSource | populate Excel template using smart markers from a DataTable in .NET | C# example of using WorkbookDesigner with a custom DataTable source | process smart markers after setting DataTable source in Aspose.Cells | generate XLSX from DataTable using Aspose.Cells smart markers
// Tags: WorkbookDesigner SetDataSource with DataTable | Aspose.Cells smart markers DataTable integration | C# generate Excel from DataTable using smart markers | custom data source for WorkbookDesigner | process smart markers after assigning data source

using System;
using System.Data;
using Aspose.Cells;

namespace WorkbookDesignerDataTableDemo
{
    // The example creates a DataTable of sales data, adds smart marker placeholders to a new workbook, assigns the DataTable to WorkbookDesigner via SetDataSource, processes the smart markers to fill the worksheet, and saves the populated workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Prepare a DataTable as a custom tabular data source
                DataTable dt = new DataTable("SalesData");
                dt.Columns.Add("Product", typeof(string));
                dt.Columns.Add("Quantity", typeof(int));
                dt.Columns.Add("Price", typeof(double));

                dt.Rows.Add("Apple", 120, 0.5);
                dt.Rows.Add("Banana", 85, 0.3);
                dt.Rows.Add("Orange", 60, 0.4);
                dt.Rows.Add("Grape", 150, 0.6);

                // 2. Create a new workbook and add smart markers
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                // Smart marker rows – note the variable name "dt" matches the name used in SetDataSource
                sheet.Cells["A2"].PutValue("&=dt.Product");
                sheet.Cells["B2"].PutValue("&=dt.Quantity");
                sheet.Cells["C2"].PutValue("&=dt.Price");

                // 3. Initialize WorkbookDesigner and assign the DataTable as its data source
                WorkbookDesigner designer = new WorkbookDesigner
                {
                    Workbook = workbook
                };

                // Assign the DataTable to the designer with a name ("dt")
                designer.SetDataSource("dt", dt);

                // 4. Process the smart markers – this will populate the worksheet with the DataTable rows
                designer.Process();

                // 5. Save the result
                string outputPath = "WorkbookDesigner_With_DataTable.xlsx";
                designer.Workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
