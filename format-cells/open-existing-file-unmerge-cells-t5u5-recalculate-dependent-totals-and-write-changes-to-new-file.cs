// Title: C# code to unmerge cells T5:U5, recalculate all formulas, and save the workbook as a new file with Aspose.Cells
// Common Searches: how to programmatically unmerge a specific cell range in Excel using Aspose.Cells C# | recalculate all worksheet formulas after editing a workbook with Aspose.Cells .NET | save a modified Excel workbook to a different filename using Aspose.Cells | detect merged cells before unmerging them in Aspose.Cells C# | pass input and output Excel file paths via command line in an Aspose.Cells application
// Tags: unmerge range T5:U5 Aspose.Cells | formula calculation Aspose.Cells .NET | save workbook as new XLSX Aspose.Cells | merged cell detection Aspose.Cells | command‑line file paths Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace UnmergeAndRecalculate
{
    // The example loads an existing XLSX file, checks whether the range T5:U5 is merged, unmerges it if needed, triggers a full workbook formula recalculation, and then saves the updated workbook to a new file. It also demonstrates optional command‑line arguments for input and output paths and includes basic error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Default file names
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Override via command‑line arguments if provided
            if (args.Length >= 1 && !string.IsNullOrWhiteSpace(args[0]))
                inputPath = args[0];
            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                outputPath = args[1];

            Console.WriteLine($"Opening workbook: {inputPath}");

            // Ensure the input file exists before attempting to load it
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Work with the first worksheet (adjust index if needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Create the range T5:U5 (zero‑based indexes: row 4, column 19, 1 row, 2 columns)
                Aspose.Cells.Range mergeRange = worksheet.Cells.CreateRange(4, 19, 1, 2);

                // Check whether any cell in the range is merged
                bool isMerged = false;
                for (int col = mergeRange.FirstColumn; col < mergeRange.FirstColumn + mergeRange.ColumnCount; col++)
                {
                    if (worksheet.Cells[mergeRange.FirstRow, col].IsMerged)
                    {
                        isMerged = true;
                        break;
                    }
                }

                if (isMerged)
                {
                    Console.WriteLine("Unmerging cells T5:U5...");
                    mergeRange.UnMerge();
                }
                else
                {
                    Console.WriteLine("Cells T5:U5 are not merged; skipping unmerge step.");
                }

                // Recalculate all formulas in the workbook
                Console.WriteLine("Recalculating formulas...");
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
            }
        }
    }
}
