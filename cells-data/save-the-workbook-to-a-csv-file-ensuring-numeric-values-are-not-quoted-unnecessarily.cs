using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsCsvExport
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate the worksheet with mixed data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["C1"].PutValue("Price");

                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(10);          // integer numeric
                cells["C2"].PutValue(0.75);        // decimal numeric

                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(5);
                cells["C3"].PutValue(0.55);

                cells["A4"].PutValue("Total");
                // Formula to sum quantities and prices (just for demonstration)
                cells["B4"].Formula = "=SUM(B2:B3)";
                cells["C4"].Formula = "=SUM(C2:C3)";

                // Calculate formulas so that values are stored
                workbook.CalculateFormula();

                // Configure CSV save options
                TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ',',                 // Use comma as delimiter
                    SeparatorString = ",",           // Explicit string version (optional)
                    Encoding = Encoding.UTF8,        // UTF-8 encoding
                    QuoteType = TxtValueQuoteType.Normal, // Quote only when necessary
                    // AlwaysQuoted is obsolete; leaving it at default (false) ensures numeric values are not quoted
                };

                // Define output file path
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ExportedData.csv");

                // Save the workbook as CSV
                workbook.Save(outputPath, csvOptions);
                Console.WriteLine($"Workbook successfully saved to CSV at: {outputPath}");

                // Verify that numeric values are not quoted by reading the file back
                Console.WriteLine("\n--- CSV Content Preview ---");
                string[] lines = File.ReadAllLines(outputPath, Encoding.UTF8);
                foreach (string line in lines)
                {
                    Console.WriteLine(line);
                }
                Console.WriteLine("--- End of Preview ---");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}