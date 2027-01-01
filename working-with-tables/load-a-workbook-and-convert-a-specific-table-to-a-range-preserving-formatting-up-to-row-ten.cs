// Title: Convert the first worksheet table to a range up to row 10 while preserving formatting with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert ListObject to range with formatting up to row 10 | TableToRangeOptions LastRow usage example in Aspose.Cells | How to preserve cell styles when converting an Excel table to a range in .NET | Convert first table in a workbook to a normal range using Aspose.Cells API
// Tags: Aspose.Cells TableToRangeOptions LastRow | ListObject conversion to range with style retention | C# Aspose.Cells table-to-range operation | restrict table conversion to specific rows Aspose.Cells | Aspose.Cells workbook table conversion sample

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

namespace TableToRangeConverter
{
    // The program loads a workbook, accesses the first worksheet, retrieves the first ListObject (table), and uses TableToRangeOptions with LastRow set to 9 to convert that table into a normal range while keeping its formatting, then saves the modified workbook to the specified output path.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: TableToRangeConverter <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet worksheet = workbook.Worksheets[0]; // Use the first worksheet

                // Ensure there is at least one table (ListObject) in the worksheet
                ListObjectCollection tables = worksheet.ListObjects;
                if (tables.Count == 0)
                {
                    Console.WriteLine("Error: No tables found in the first worksheet.");
                    return;
                }

                // Use the first table for conversion
                ListObject table = tables[0];

                // Prepare conversion options: convert up to row 10 (zero‑based index 9)
                TableToRangeOptions options = new TableToRangeOptions
                {
                    LastRow = 9 // Row index for the 10th row
                };

                // Convert the table to a normal range while preserving formatting
                table.ConvertToRange(options);

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Table successfully converted to range and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
