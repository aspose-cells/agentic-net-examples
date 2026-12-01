// Title: Save an Aspose.Cells workbook as CSV with original data types preserved using TxtSaveOptions (C#)
// Common Searches: C# Aspose.Cells export worksheet to CSV preserving number and date formats | How to keep cell formatting when saving Excel to CSV with Aspose.Cells | Use TxtSaveOptions DisplayStyle to retain original data types in CSV output | Aspose.Cells CSV export with UTF-8 encoding and custom delimiter in C# | Save only active sheet as CSV while maintaining data representations using Aspose.Cells
// Tags: Aspose.Cells TxtSaveOptions CSV generation | preserve cell data types Aspose.Cells | DisplayStyle format strategy for CSV | C# export active worksheet as CSV | UTF-8 encoded CSV with Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace SaveWorkbookAsCsvPreserveTypes
{
    // The example creates a workbook with text, integers, currency‑formatted decimals, dates, and booleans, applies appropriate styles, configures TxtSaveOptions to use a comma separator, UTF‑8 encoding, and the DisplayStyle strategy, then saves the active worksheet as a CSV file while preserving the original data representations.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with diverse data types
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Text
                cells["A1"].PutValue("Product");
                cells["A2"].PutValue("Apple");
                cells["A3"].PutValue("Banana");

                // Integer
                cells["B1"].PutValue("Quantity");
                cells["B2"].PutValue(150);
                cells["B3"].PutValue(200);

                // Decimal with formatting
                cells["C1"].PutValue("Price");
                cells["C2"].PutValue(0.99);
                cells["C3"].PutValue(1.49);
                // Apply currency format to price column
                Style currencyStyle = workbook.CreateStyle();
                currencyStyle.Number = 164; // Built‑in currency format
                cells["C2"].SetStyle(currencyStyle);
                cells["C3"].SetStyle(currencyStyle);

                // Date
                cells["D1"].PutValue("ReleaseDate");
                cells["D2"].PutValue(new DateTime(2023, 5, 1));
                cells["D3"].PutValue(new DateTime(2023, 6, 15));
                // Apply date format
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Number = 14; // Built‑in short date format
                cells["D2"].SetStyle(dateStyle);
                cells["D3"].SetStyle(dateStyle);

                // Boolean
                cells["E1"].PutValue("InStock");
                cells["E2"].PutValue(true);
                cells["E3"].PutValue(false);

                // -----------------------------------------------------------------
                // 2. Configure TxtSaveOptions to preserve data representation
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    // Use comma as CSV delimiter
                    Separator = ',',
                    // Ensure UTF‑8 encoding for full character support
                    Encoding = Encoding.UTF8,
                    // Export values as they appear in the UI (respect number/date formats)
                    FormatStrategy = CellValueFormatStrategy.DisplayStyle,
                    // Do not quote every field; only when necessary
                    AlwaysQuoted = false,
                    // Export only the active sheet (standard CSV behavior)
                    ExportAllSheets = false,
                    // Keep separators for blank rows (optional, set to false to omit empty lines)
                    KeepSeparatorsForBlankRow = false
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook as CSV
                // -----------------------------------------------------------------
                string outputCsvPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleOutput.csv");
                workbook.Save(outputCsvPath, saveOptions);

                Console.WriteLine($"Workbook successfully saved as CSV to: {outputCsvPath}");
                Console.WriteLine();
                Console.WriteLine("=== CSV Content Preview ===");
                Console.WriteLine(File.ReadAllText(outputCsvPath, Encoding.UTF8));
            }
            catch (Exception ex)
            {
                // Any exception is reported directly – no hidden failures
                Console.Error.WriteLine("An error occurred while saving the workbook as CSV:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
