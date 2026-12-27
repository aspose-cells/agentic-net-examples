using System;
using System.IO;
using Aspose.Cells;

namespace IdentifyErrorHandlingFormulas
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: IdentifyErrorHandlingFormulas.exe &lt;inputWorkbookPath&gt; [outputWorkbookPath]
        /// </summary>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Please provide the path to the input workbook as the first argument.");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length > 1 ? args[1] : "ErrorHandlingFormulas.xlsx";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the source workbook
                Workbook sourceWorkbook = new Workbook(inputPath);

                // Prepare a workbook to store the results
                Workbook resultWorkbook = new Workbook();
                resultWorkbook.Worksheets.Clear(); // remove default sheet
                Worksheet resultSheet = resultWorkbook.Worksheets.Add("FormulasWithErrorHandling");

                // Write header row
                resultSheet.Cells[0, 0].PutValue("Source Sheet");
                resultSheet.Cells[0, 1].PutValue("Cell Address");
                resultSheet.Cells[0, 2].PutValue("Formula");

                int resultRow = 1; // start after header

                // Iterate through all worksheets and cells
                foreach (Worksheet sheet in sourceWorkbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            if (cell == null) continue;

                            // Check if the cell contains a formula
                            if (!string.IsNullOrEmpty(cell.Formula) && ContainsErrorHandling(cell.Formula))
                            {
                                // Record the finding in the result sheet
                                resultSheet.Cells[resultRow, 0].PutValue(sheet.Name);
                                resultSheet.Cells[resultRow, 1].PutValue(cell.Name);
                                resultSheet.Cells[resultRow, 2].PutValue(cell.Formula);
                                resultRow++;
                            }
                        }
                    }
                }

                // If no formulas were found, inform the user
                if (resultRow == 1)
                {
                    Console.WriteLine("No formulas containing IFERROR or IFNA were found.");
                }
                else
                {
                    // Auto-fit columns for better readability
                    resultSheet.AutoFitColumns();

                    // Save the result workbook
                    resultWorkbook.Save(outputPath);
                    Console.WriteLine($"Export completed. Results saved to: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                // Log the error to console
                Console.Error.WriteLine($"An exception occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Determines whether a formula contains error‑handling constructs (IFERROR or IFNA).
        /// The check is case‑insensitive and looks for the exact function names.
        /// </summary>
        /// <param name="formula">The formula string to examine.</param>
        /// <returns>True if the formula contains IFERROR or IFNA; otherwise false.</returns>
        private static bool ContainsErrorHandling(string formula)
        {
            if (string.IsNullOrEmpty(formula))
                return false;

            // Remove leading '=' if present for a cleaner search
            string trimmed = formula.StartsWith("=") ? formula.Substring(1) : formula;

            return trimmed.IndexOf("IFERROR", StringComparison.OrdinalIgnoreCase) >= 0 ||
                   trimmed.IndexOf("IFNA", StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}