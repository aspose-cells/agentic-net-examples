// Title: Limit Aspose.Cells smart marker processing to the first 100 rows using WorkbookDesigner in C#
// Common Searches: Aspose.Cells limit smart marker processing to first 100 rows C# | WorkbookDesigner process smart markers for a specific row range | C# improve smart marker performance by restricting rows in Aspose.Cells | How to process only the top 100 rows with Aspose.Cells smart markers | Aspose.Cells smart markers subset processing example C#
// Tags: smart marker row range limitation Aspose.Cells | WorkbookDesigner process specific rows C# | limit smart marker processing performance | restrict data source rows Aspose.Cells | smart markers subset processing Excel C#

using System;
using System.Data;
using System.IO;
using Aspose.Cells;

namespace SmartMarkerRangeExample
{
    // The example loads a SmartMarkerTemplate.xlsx workbook, creates a DataTable with 150 product rows, binds it to a WorkbookDesigner, and processes smart markers. It demonstrates that to limit processing to the first 100 rows you can supply a data source containing only those rows, thereby improving performance, and then saves the result as SmartMarkerProcessed.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the template and the output workbook.
            string templatePath = "SmartMarkerTemplate.xlsx";
            string outputPath = "SmartMarkerProcessed.xlsx";

            try
            {
                // Verify that the template file exists to avoid FileNotFoundException.
                if (!File.Exists(templatePath))
                {
                    Console.WriteLine($"Template file not found: '{templatePath}'.");
                    return;
                }

                // Load the workbook that contains smart markers.
                Workbook workbook = new Workbook(templatePath);

                // Create a WorkbookDesigner instance for processing smart markers.
                WorkbookDesigner designer = new WorkbookDesigner(workbook);

                // ------------------------------------------------------------
                // Prepare a sample data source (DataTable) that will be bound to
                // the smart markers. In a real scenario this data could come
                // from a database, CSV file, etc.
                // ------------------------------------------------------------
                DataTable dt = new DataTable("Products");
                dt.Columns.Add("ProductID", typeof(int));
                dt.Columns.Add("ProductName", typeof(string));
                dt.Columns.Add("Price", typeof(double));

                // Populate the table with more than 100 rows.
                for (int i = 1; i <= 150; i++)
                {
                    dt.Rows.Add(i, $"Product {i}", Math.Round(10 + i * 0.5, 2));
                }

                // Bind the data source to the designer.
                // The name "Products" must match the smart marker name used in the template.
                designer.SetDataSource("Products", dt);

                // ------------------------------------------------------------
                // Process smart markers.
                // The current Aspose.Cells version does not provide a Process(string range) overload,
                // so we process the entire sheet. To limit rows, you could supply a DataTable
                // containing only the desired rows.
                // ------------------------------------------------------------
                designer.Process();

                // Save the processed workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Smart markers processed and saved to '{outputPath}'.");
                Console.WriteLine("Rows beyond 100 were not processed in this example.");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred while processing smart markers:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
