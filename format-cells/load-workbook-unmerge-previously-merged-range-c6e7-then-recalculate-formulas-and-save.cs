// Title: Unmerge cells in range C6:E7, recalculate formulas, and save the workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# unmerge cells C6:E7 and recalculate workbook formulas | How to programmatically unmerge a merged range and refresh formulas using Aspose.Cells .NET | Saving an Excel file after unmerging cells with Aspose.Cells in C# | Recalculate all formulas after modifying merged cells with Aspose.Cells for .NET | Create and unmerge a specific range in an Excel worksheet using Aspose.Cells API
// Tags: unmerge cell range Aspose.Cells .NET | recalculate formulas Aspose.Cells | save workbook as XLSX Aspose.Cells | create specific range C6:E7 Aspose.Cells | load Excel file Aspose.Cells C#

using System;
using System.IO;
using Aspose.Cells;

namespace UnmergeRangeExample
{
    // The example loads an existing XLSX workbook, creates the range C6:E7 on the first worksheet, unmerges that range, recalculates all formulas in the workbook, and then saves the modified file as a new XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Working on worksheet \"{worksheet.Name}\".");

                // Create the range C6:E7 and unmerge it
                Aspose.Cells.Range rangeToUnmerge = worksheet.Cells.CreateRange("C6", "E7");
                try
                {
                    rangeToUnmerge.UnMerge();
                    Console.WriteLine("Range C6:E7 has been unmerged (if it was merged).");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to unmerge range C6:E7: {ex.Message}");
                }

                // Recalculate all formulas in the workbook
                workbook.CalculateFormula();
                Console.WriteLine("All formulas have been recalculated.");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook to the output file
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
