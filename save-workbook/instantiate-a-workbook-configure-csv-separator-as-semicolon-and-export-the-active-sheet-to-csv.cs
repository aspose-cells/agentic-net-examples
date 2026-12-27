using System;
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
                // 1. Create a new workbook and get the active worksheet
                Workbook workbook = new Workbook();
                Worksheet activeSheet = workbook.Worksheets[0];

                // 2. Populate some sample data
                activeSheet.Cells["A1"].PutValue("Name");
                activeSheet.Cells["B1"].PutValue("Age");
                activeSheet.Cells["A2"].PutValue("John");
                activeSheet.Cells["B2"].PutValue(30);
                activeSheet.Cells["A3"].PutValue("Alice");
                activeSheet.Cells["B3"].PutValue(25);

                // 3. Configure CSV save options with semicolon as the separator
                TxtSaveOptions csvOptions = new TxtSaveOptions(SaveFormat.Csv)
                {
                    Separator = ';',               // Set semicolon as delimiter
                    Encoding = Encoding.UTF8,      // Optional: define encoding
                    ExportAllSheets = false        // Export only the active sheet (default)
                };

                // 4. Define output file path
                string outputFile = "ActiveSheet_Semicolon.csv";

                // 5. Save the active sheet as CSV using the configured options
                workbook.Save(outputFile, csvOptions);

                Console.WriteLine($"Workbook successfully exported to CSV with semicolon separator: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during CSV export:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}