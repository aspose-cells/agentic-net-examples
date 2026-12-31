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
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                //    Some cells contain commas to demonstrate proper escaping.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header row
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Name");
                cells["C1"].PutValue("Description");

                // Data rows (note the commas inside the text)
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("Apple, Inc.");
                cells["C2"].PutValue("Fresh, juicy fruit");

                cells["A3"].PutValue(2);
                cells["B3"].PutValue("Orange, Ltd.");
                cells["C3"].PutValue("Citrus, sweet and sour");

                cells["A4"].PutValue(3);
                cells["B4"].PutValue("Banana");
                cells["C4"].PutValue("Tropical fruit, yellow");

                // -----------------------------------------------------------------
                // 2. Define the range to be exported (A1:C4).
                //    CellArea uses zero‑based indexes.
                // -----------------------------------------------------------------
                CellArea exportArea = new CellArea
                {
                    StartRow = 0,   // Row 1 (A1)
                    EndRow = 3,     // Row 4
                    StartColumn = 0, // Column A
                    EndColumn = 2   // Column C
                };

                // -----------------------------------------------------------------
                // 3. Configure TxtSaveOptions for CSV output.
                //    - Separator: comma
                //    - QuoteType: Normal (quotes only when needed)
                //    - ExportArea: the range defined above
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    Separator = ',',                     // Use comma as delimiter
                    SeparatorString = ",",
                    QuoteType = TxtValueQuoteType.Normal, // Quote only when necessary
                    ExportAllSheets = false,             // Export only the active sheet
                    ExportArea = exportArea,             // Restrict export to the defined range
                    Encoding = Encoding.UTF8             // UTF‑8 encoding
                };

                // -----------------------------------------------------------------
                // 4. Save the defined range to a CSV file.
                // -----------------------------------------------------------------
                string outputCsvPath = "ExportedRange.csv";

                // Ensure the directory exists to avoid FileNotFoundException
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputCsvPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputCsvPath, saveOptions);

                Console.WriteLine($"Range A1:C4 has been successfully exported to \"{outputCsvPath}\".");
                Console.WriteLine("Cells containing commas are correctly escaped with double quotes.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the CSV export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}