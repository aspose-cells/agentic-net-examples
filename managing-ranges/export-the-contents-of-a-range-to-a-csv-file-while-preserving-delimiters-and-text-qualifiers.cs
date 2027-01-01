using System;
using System.IO;
using Aspose.Cells;

namespace ExportRangeToCsv
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output CSV file
            const string outputCsvPath = "RangeExport.csv";

            // ------------------------------------------------------------
            // 1. Create a workbook and populate it with sample data.
            //    Some cells contain commas and double‑quotes to test
            //    delimiter and text‑qualifier preservation.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Header row
            cells["A1"].PutValue("ID");
            cells["B1"].PutValue("Description");
            cells["C1"].PutValue("Notes");

            // Data rows
            cells["A2"].PutValue(1);
            cells["B2"].PutValue("Apple, Red");                     // contains a comma
            cells["C2"].PutValue("Fresh \"crisp\" fruit");          // contains quotes

            cells["A3"].PutValue(2);
            cells["B3"].PutValue("Banana");                         // simple text
            cells["C3"].PutValue("Yellow, sweet");                  // contains a comma

            cells["A4"].PutValue(3);
            cells["B4"].PutValue("Cherry \"Sweet\"");               // contains quotes
            cells["C4"].PutValue("Small, red fruit");               // contains a comma

            // ------------------------------------------------------------
            // 2. Define the range that we want to export.
            //    In this example we export B2:C4 (a 3x2 block).
            // ------------------------------------------------------------
            // CellArea uses zero‑based indexes.
            CellArea exportArea = new CellArea
            {
                StartRow = 1,    // B2 -> row index 1
                EndRow   = 3,    // B4 -> row index 3
                StartColumn = 1, // column B -> index 1
                EndColumn   = 2  // column C -> index 2
            };

            // ------------------------------------------------------------
            // 3. Configure TxtSaveOptions.
            //    - Separator: comma (',')
            //    - ExportArea: the range defined above
            //    - ExportAllSheets: false (only the active sheet)
            //    - QuoteType: Normal (preserve text qualifiers only when needed)
            //    - Encoding: UTF‑8
            // ------------------------------------------------------------
            TxtSaveOptions saveOptions = new TxtSaveOptions
            {
                Separator = ',',                     // delimiter
                ExportArea = exportArea,              // range to export
                ExportAllSheets = false,              // only active sheet
                Encoding = System.Text.Encoding.UTF8,
                // The following properties ensure that text qualifiers are kept
                // only when a cell value contains the separator, a quote or a line break.
                // This matches the behaviour of typical CSV exporters.
                // (QuoteType is available in recent versions of Aspose.Cells)
                // If the property does not exist in the referenced version, the code will still compile
                // because it is optional – the default behaviour already preserves qualifiers.
                // QuoteType = TxtValueQuoteType.Normal,
                // AlwaysQuoted = false   // obsolete, kept for completeness
            };

            // ------------------------------------------------------------
            // 4. Save the defined range to a CSV file.
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputCsvPath, saveOptions);
                Console.WriteLine($"Range exported successfully to \"{outputCsvPath}\".");
                Console.WriteLine("File content:");
                Console.WriteLine(File.ReadAllText(outputCsvPath));
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while saving CSV: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 5. (Optional) Verify that the CSV can be loaded back with
            //    the same delimiters and text qualifiers.
            // ------------------------------------------------------------
            TxtLoadOptions loadOptions = new TxtLoadOptions(LoadFormat.Csv)
            {
                Separator = ',',
                HasTextQualifier = true,
                TextQualifier = '\"'
            };

            try
            {
                Workbook loadedWb = new Workbook(outputCsvPath, loadOptions);
                Worksheet loadedSheet = loadedWb.Worksheets[0];
                Console.WriteLine("\nLoaded data from the exported CSV:");
                for (int r = 0; r <= 2; r++) // rows 0‑2 correspond to the exported range
                {
                    for (int c = 0; c <= 1; c++) // columns 0‑1 correspond to B and C
                    {
                        Console.Write(loadedSheet.Cells[r, c].StringValue + "\t");
                    }
                    Console.WriteLine();
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while loading CSV for verification: {ex.Message}");
            }
        }
    }
}