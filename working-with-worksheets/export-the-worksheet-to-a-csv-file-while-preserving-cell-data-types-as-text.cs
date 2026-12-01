// Title: Export a worksheet to CSV as plain text using Aspose.Cells TxtSaveOptions in C#
// Common Searches: Aspose.Cells C# export worksheet to CSV preserving data types as text | How to save an Excel sheet as comma‑separated values with TxtSaveOptions in .NET | Export only the active worksheet to UTF‑8 CSV using Aspose.Cells | C# generate CSV from a workbook with quoting only when required | Convert Aspose.Cells workbook to CSV while keeping numbers and dates as strings
// Tags: TxtSaveOptions CSV configuration | active sheet CSV export | UTF-8 CSV encoding Aspose.Cells | normal quoting for CSV fields | C# plain text CSV from workbook

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace ExportWorksheetToCsv
{
    // The example creates a Workbook, fills the first worksheet with mixed data types (text, numbers, dates, booleans), configures TxtSaveOptions to use a comma separator, UTF‑8 encoding, export only the active sheet, and apply normal quoting. It then saves the worksheet as a plain‑text CSV file and demonstrates reading the generated file for preview while handling possible I/O or Aspose.Cells exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output CSV file path
            string outputCsvPath = "ExportedData.csv";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate a worksheet with mixed data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("Text");
                sheet.Cells["B1"].PutValue("Number");
                sheet.Cells["C1"].PutValue("Date");
                sheet.Cells["D1"].PutValue("Boolean");

                // Data rows
                sheet.Cells["A2"].PutValue("Sample text");
                sheet.Cells["B2"].PutValue(12345.67);               // numeric
                sheet.Cells["C2"].PutValue(new DateTime(2023, 12, 31)); // date
                sheet.Cells["D2"].PutValue(true);                  // boolean

                sheet.Cells["A3"].PutValue("Another string");
                sheet.Cells["B3"].PutValue(-9876);                 // integer
                sheet.Cells["C3"].PutValue(DateTime.Now);          // current date/time
                sheet.Cells["D3"].PutValue(false);                 // boolean

                // ------------------------------------------------------------
                // 2. Configure TxtSaveOptions to export everything as text
                // ------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    // Use comma as CSV separator
                    Separator = ',',
                    // Ensure UTF-8 encoding (handles any characters)
                    Encoding = Encoding.UTF8,
                    // Export only the active sheet (behaviour similar to Excel)
                    ExportAllSheets = false,
                    // Quote fields only when required (replaces obsolete AlwaysQuoted)
                    QuoteType = TxtValueQuoteType.Normal
                };

                // ------------------------------------------------------------
                // 3. Save the worksheet as CSV using the configured options
                // ------------------------------------------------------------
                workbook.Save(outputCsvPath, saveOptions);

                Console.WriteLine($"Worksheet successfully exported to CSV at: {Path.GetFullPath(outputCsvPath)}");
                Console.WriteLine("CSV content preview:");
                Console.WriteLine("----------------------------------------");

                // Safely read the generated CSV file
                if (File.Exists(outputCsvPath))
                {
                    try
                    {
                        Console.WriteLine(File.ReadAllText(outputCsvPath));
                    }
                    catch (Exception readEx)
                    {
                        Console.Error.WriteLine("Error reading the generated CSV file:");
                        Console.Error.WriteLine(readEx.Message);
                    }
                }
                else
                {
                    Console.Error.WriteLine("CSV file was not created.");
                }

                Console.WriteLine("----------------------------------------");
            }
            catch (Exception ex)
            {
                // Report any exception (e.g., file I/O, Aspose.Cells errors)
                Console.Error.WriteLine("An error occurred while exporting the worksheet to CSV:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
