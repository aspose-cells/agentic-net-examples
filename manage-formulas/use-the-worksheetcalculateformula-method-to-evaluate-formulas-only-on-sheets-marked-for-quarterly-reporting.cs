// Title: Calculate formulas only on quarterly‑marked worksheets using Worksheet.CalculateFormula in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# calculate formulas on worksheets that contain 'Quarterly' in the name | How to run Worksheet.CalculateFormula only for sheets marked with a specific cell value in Aspose.Cells | Selective formula evaluation in an Excel workbook using Aspose.Cells .NET API | Skip non‑quarterly sheets when calculating formulas with Aspose.Cells | C# example for conditional worksheet calculation based on marker cell
// Tags: Worksheet.CalculateFormula selective evaluation | filter worksheets by name Aspose.Cells | marker cell based worksheet selection | quarterly report formula calculation Aspose.Cells | C# conditional Excel sheet calculation | calculate formulas on specific sheets .NET

using System;
using System.IO;
using Aspose.Cells;

namespace QuarterlyFormulaEvaluator
{
    // The program loads an Excel workbook, detects worksheets designated for quarterly reporting either by a name containing "Quarterly" or by the marker text "QuarterlyReport" in cell A1, invokes Worksheet.CalculateFormula with full‑calculation enabled on those sheets, prints the first calculated formula result for verification, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: QuarterlyFormulaEvaluator <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    bool isQuarterly = false;

                    // Marker 1: worksheet name contains "Quarterly"
                    if (sheet.Name.IndexOf("Quarterly", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        isQuarterly = true;
                    }
                    else
                    {
                        // Marker 2: cell A1 contains "QuarterlyReport"
                        Cell markerCell = sheet.Cells["A1"];
                        string markerValue = markerCell?.StringValue?.Trim();
                        if (!string.IsNullOrWhiteSpace(markerValue) &&
                            markerValue.Equals("QuarterlyReport", StringComparison.OrdinalIgnoreCase))
                        {
                            isQuarterly = true;
                        }
                    }

                    if (isQuarterly)
                    {
                        Console.WriteLine($"Evaluating formulas on worksheet \"{sheet.Name}\"...");

                        try
                        {
                            // Calculate formulas only for this worksheet
                            sheet.CalculateFormula(new CalculationOptions(), true);
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Error calculating formulas on sheet \"{sheet.Name}\": {ex.Message}");
                        }

                        // Output a sample of calculated values for verification
                        PrintFirstFormulaResult(sheet);
                    }
                    else
                    {
                        Console.WriteLine($"Skipping worksheet \"{sheet.Name}\" (not marked for quarterly reporting).");
                    }
                }

                // Save the workbook with calculated values
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="sheet">The worksheet to inspect.</param>
        private static void PrintFirstFormulaResult(Worksheet sheet)
        {
            Cells cells = sheet.Cells;
            foreach (Cell cell in cells)
            {
                if (!string.IsNullOrEmpty(cell.Formula))
                {
                    // After CalculateFormula, the cell's Value property holds the result.
                    Console.WriteLine($"  Formula in {cell.Name}: {cell.Formula} => {cell.Value}");
                    break;
                }
            }
        }
    }
}
