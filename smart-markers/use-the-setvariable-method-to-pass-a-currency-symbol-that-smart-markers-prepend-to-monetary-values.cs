// Title: How to prepend a custom currency symbol to smart marker values using Aspose.Cells SetVariable in C#
// Common Searches: C# Aspose.Cells SetVariable example for adding currency symbol to smart markers | prepend dollar sign to price smart markers with Aspose.Cells WorkbookDesigner | using Aspose.Cells smart markers to format monetary values with a variable currency symbol | Aspose.Cells SetDataSource variable for currency symbol in Excel export C# | how to bind a currency symbol variable to smart markers in Aspose.Cells | Excel smart markers with custom prefix for price column using Aspose.Cells C#
// Tags: Aspose.Cells SetVariable for currency symbol | smart markers custom prefix in Excel | WorkbookDesigner variable binding C# | Excel monetary value formatting Aspose.Cells | C# smart markers with variable currency

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerCurrencyExample
{
    // Demonstrates using WorkbookDesigner.SetDataSource to define a "CurrencySymbol" variable, then applying it in smart markers ("&=$CurrencySymbol&=Price") so each price value is prefixed with the specified currency symbol before exporting the workbook to XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Template";

                // 2. Build a simple template with smart markers.
                // Header row
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");

                // Data rows using smart markers.
                // &= indicates a smart marker. The variable "CurrencySymbol" will be
                // prepended to the value of the "Price" field.
                sheet.Cells["A2"].PutValue("&=Product");
                sheet.Cells["B2"].PutValue("&=$CurrencySymbol&=Price");

                // 3. Prepare a DataTable that will be bound to the smart markers.
                DataTable dt = new DataTable("Products");
                dt.Columns.Add("Product", typeof(string));
                dt.Columns.Add("Price", typeof(double));

                dt.Rows.Add("Apple", 1.25);
                dt.Rows.Add("Banana", 0.80);
                dt.Rows.Add("Orange", 1.10);

                // 4. Create a WorkbookDesigner, set the data source and the variable.
                WorkbookDesigner designer = new WorkbookDesigner(workbook);
                designer.SetDataSource(dt);                     // Bind the DataTable.
                designer.SetDataSource("CurrencySymbol", "$"); // Currency symbol variable.

                // 5. Process the smart markers.
                designer.Process();

                // 6. Save the result.
                string outputPath = "SmartMarkerCurrencyResult.xlsx";

                // Ensure the directory exists before saving.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
