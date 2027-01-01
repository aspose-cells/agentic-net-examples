// Title: Replace text case‑insensitively in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# replace string in workbook without case sensitivity | How to change all occurrences of 'total revenue' to 'Revenue Total' in an XLSX file using Aspose.Cells | C# case‑insensitive find and replace across all worksheets with Aspose.Cells | Replace partial cell text in Excel using ReplaceOptions in Aspose.Cells .NET | Bulk text substitution in .xlsx using Aspose.Cells library
// Tags: Aspose.Cells ReplaceOptions case-insensitive | Excel workbook text replace C# | bulk find replace Aspose.Cells XLSX | partial cell content replacement .NET | replace string across worksheets Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsReplaceDemo
{
    // The example loads an input.xlsx workbook with Aspose.Cells, configures ReplaceOptions for a case‑insensitive, non‑entire‑cell match, replaces every occurrence of the phrase "total revenue" with "Revenue Total" throughout all worksheets, reports the number of replacements, and saves the modified file as output.xlsx while handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: \"{inputPath}\"");
                    return;
                }

                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);

                // Set replace options for case‑insensitive search
                ReplaceOptions options = new ReplaceOptions
                {
                    CaseSensitive = false,
                    MatchEntireCellContents = false
                };

                // Perform the replace across the entire workbook
                int replacedCount = workbook.Replace("total revenue", "Revenue Total", options);
                Console.WriteLine($"Total occurrences replaced: {replacedCount}");

                // Save the modified workbook to the output file
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
