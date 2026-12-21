// Title: Calculate formulas only on the 'Summary' worksheet using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells calculate formulas only on the Summary worksheet | How to recalculate a single sheet in an Excel workbook using Aspose.Cells | Use Worksheet.CalculateFormula to evaluate formulas without processing the whole workbook | Aspose.Cells partial workbook calculation example in C# | Calculate formulas for one sheet while leaving other sheets unchanged
// Tags: Worksheet.CalculateFormula single sheet Aspose.Cells | partial formula evaluation C# Aspose.Cells | calculate formulas on specific worksheet | recalculate only Summary sheet Excel | Aspose.Cells workbook partial calculation

using System;
using System.IO;
using Aspose.Cells;

namespace CalculateFormulaForSummarySheet
{
    // The sample loads an Excel workbook, finds the worksheet named "Summary", displays any existing formula results, then calls Worksheet.CalculateFormula with a CalculationOptions object and the flag set to true to evaluate formulas only on that sheet. After calculation the updated values are printed and the workbook is saved, leaving other worksheets untouched.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect at least one argument: path to the input Excel file.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: CalculateFormulaForSummarySheet <inputFilePath> [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "CalculatedOutput.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputPath);

                // Find the worksheet named "Summary".
                Worksheet summarySheet = null;
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    if (string.Equals(ws.Name, "Summary", StringComparison.OrdinalIgnoreCase))
                    {
                        summarySheet = ws;
                        break;
                    }
                }

                if (summarySheet == null)
                {
                    Console.WriteLine("Error: No worksheet named \"Summary\" was found in the workbook.");
                    return;
                }

                // Show formula results before calculation (if any).
                Console.WriteLine("Before calculation:");
                PrintFormulaResults(summarySheet);

                // Calculate formulas only for the "Summary" worksheet.
                // Use Worksheet.CalculateFormula(CalculationOptions, bool) overload.
                CalculationOptions calcOptions = new CalculationOptions();
                summarySheet.CalculateFormula(calcOptions, true);

                // Show results after calculation.
                Console.WriteLine("\nAfter calculation:");
                PrintFormulaResults(summarySheet);

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook with calculated values.
                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\" with formulas in \"Summary\" calculated.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <param name="sheet">The worksheet to inspect.</param>
        private static void PrintFormulaResults(Worksheet sheet)
        {
            Cells cells = sheet.Cells;
            bool anyFormula = false;

            foreach (Cell cell in cells)
            {
                if (!string.IsNullOrEmpty(cell.Formula))
                {
                    anyFormula = true;
                    string address = cell.Name;
                    string formula = cell.Formula;
                    string value = cell.Value?.ToString() ?? "null";

                    Console.WriteLine($"{address}: Formula = \"{formula}\", Value = \"{value}\"");
                }
            }

            if (!anyFormula)
            {
                Console.WriteLine("No formulas found in this worksheet.");
            }
        }
    }
}
