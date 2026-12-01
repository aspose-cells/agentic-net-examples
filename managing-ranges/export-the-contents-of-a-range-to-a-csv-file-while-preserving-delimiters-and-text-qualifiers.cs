// Title: Export a specific cell range to a CSV file while preserving commas and quotes with Aspose.Cells for .NET
// Common Searches: Aspose.Cells export selected range to CSV preserving delimiters C# | How to save Excel cells that contain commas and quotes as CSV using TxtSaveOptions | C# code to export A1:C3 range to CSV with proper quoting in Aspose.Cells | Set ExportArea and QuoteType for CSV output in Aspose.Cells .NET | Partial worksheet CSV export while keeping text qualifiers in C#
// Tags: export range to CSV Aspose.Cells | TxtSaveOptions ExportArea configuration | preserve commas and quotes in CSV output | normal quote type CSV Aspose.Cells | comma separator CSV Aspose.Cells .NET | partial worksheet CSV export C# | UTF-8 encoding CSV Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportRangeToCsv
{
    // The example creates a workbook, fills cells with commas and double quotes, defines a CellArea (A1:C3), configures TxtSaveOptions with a comma separator, UTF‑8 encoding, ExportArea, Normal quote type and no forced quoting, then saves only that range to a CSV file while preserving delimiters and text qualifiers.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                //    Some cells contain commas and double quotes to test delimiters
                //    and text qualifiers preservation.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header row
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Description");
                sheet.Cells["C1"].PutValue("Notes");

                // Data rows with commas and quotes
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Apple, Red");                     // comma inside text
                sheet.Cells["C2"].PutValue("He said \"Fresh\"");               // quotes inside text

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Banana");                         // simple text
                sheet.Cells["C3"].PutValue("Contains, commas, and \"quotes\""); // both comma and quotes

                // -----------------------------------------------------------------
                // 2. Define the range to export (A1:C3 in this example).
                // -----------------------------------------------------------------
                CellArea exportArea = new CellArea
                {
                    StartRow = 0,   // zero‑based index (A1)
                    EndRow = 2,     // third row (A3)
                    StartColumn = 0,
                    EndColumn = 2   // column C
                };

                // -----------------------------------------------------------------
                // 3. Configure TxtSaveOptions to preserve delimiters and text qualifiers.
                // -----------------------------------------------------------------
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    // Use comma as the CSV delimiter
                    Separator = ',',
                    SeparatorString = ",",
                    // Ensure UTF‑8 encoding (handles any Unicode characters)
                    Encoding = System.Text.Encoding.UTF8,
                    // Export only the defined range
                    ExportArea = exportArea,
                    // Use normal quoting – cells that contain the separator,
                    // line breaks or the quote character will be wrapped in quotes.
                    QuoteType = TxtValueQuoteType.Normal,
                    // Do not force quoting of every field (only when needed)
                    AlwaysQuoted = false
                };

                // -----------------------------------------------------------------
                // 4. Save the defined range to a CSV file.
                // -----------------------------------------------------------------
                string outputCsvPath = "ExportedRange.csv";
                workbook.Save(outputCsvPath, saveOptions);

                Console.WriteLine($"Range exported successfully to '{Path.GetFullPath(outputCsvPath)}'.");
                Console.WriteLine("File content:");
                Console.WriteLine(File.ReadAllText(outputCsvPath));
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while exporting the range to CSV:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
