// Title: Merge cells F4:G5, insert a SUM formula, and save the worksheet as CSV using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# merge a range and export to CSV | add a formula that references a merged cell in Aspose.Cells | calculate workbook formulas before saving as CSV with Aspose.Cells | load workbook, merge cells F4:G5 and write SUM formula using Aspose.Cells .NET
// Tags: merge cells F4:G5 using Aspose.Cells API | SUM formula referencing merged cell in C# | save worksheet as CSV with Aspose.Cells | force formula calculation before CSV export | create range and merge operation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsMergeAndExport
{
    // The example loads an input.xlsx workbook, merges the cells F4 through G5 on the first worksheet, places a =SUM(F4) formula in cell A1, forces formula calculation, and then saves the worksheet as output.csv, handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input file path
            string inputPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default file name in the executable directory
                inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            }

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Access the first worksheet (index 0)
                Worksheet worksheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Merge cells F4:G5
                // -------------------------------------------------
                // Create a range that spans from F4 to G5 and merge it
                AsposeRange mergeRange = worksheet.Cells.CreateRange("F4", "G5");
                mergeRange.Merge();

                // -------------------------------------------------
                // 2. Insert a formula that references the merged cell
                // -------------------------------------------------
                // The top‑left cell of the merged area is F4. We'll place a formula in A1 that sums the merged area.
                Cell formulaCell = worksheet.Cells["A1"];
                formulaCell.Formula = "=SUM(F4)";

                // Optionally calculate the formula so the value is stored before saving as CSV
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 3. Export the worksheet to CSV
                // -------------------------------------------------
                string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.csv");
                workbook.Save(outputPath, SaveFormat.Csv);

                Console.WriteLine("Processing completed successfully.");
                Console.WriteLine($"Input workbook : {inputPath}");
                Console.WriteLine($"Merged range    : F4:G5");
                Console.WriteLine($"Formula placed : A1 = {formulaCell.Formula}");
                Console.WriteLine($"CSV output      : {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
