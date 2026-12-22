using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace VolatileFunctionReport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook
            string inputPath = "input.xlsx";

            // Path where the report will be saved
            string outputPath = "volatile_cells_report.txt";

            // Verify that the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file not found at '{inputPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Recalculate all formulas in the workbook
                workbook.CalculateFormula();

                // List to hold addresses of cells containing volatile functions
                List<string> volatileCellAddresses = new List<string>();

                // Common volatile functions in Excel
                string[] volatileFunctions = new[]
                {
                    "NOW", "TODAY", "RAND", "RANDBETWEEN", "OFFSET", "INDIRECT",
                    "INFO", "CELL", "AREAS", "CHOOSE", "HYPERLINK"
                };

                // Iterate through each worksheet in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Determine the used range to limit iteration
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    // Scan each cell within the used range
                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];

                            // Process only cells that contain a formula
                            if (cell.IsFormula)
                            {
                                string formula = cell.Formula;
                                if (!string.IsNullOrEmpty(formula))
                                {
                                    // Check if the formula uses any volatile function
                                    foreach (string vf in volatileFunctions)
                                    {
                                        // Look for function name followed by '(' to avoid false positives
                                        if (formula.IndexOf(vf + "(", StringComparison.OrdinalIgnoreCase) >= 0)
                                        {
                                            // Record the cell address in the format SheetName!A1
                                            string address = $"{sheet.Name}!{cell.Name}";
                                            volatileCellAddresses.Add(address);
                                            break; // No need to check other functions for this cell
                                        }
                                    }
                                }
                            }
                        }
                    }
                }

                // Write the collected addresses to the report file
                try
                {
                    File.WriteAllLines(outputPath, volatileCellAddresses);
                    Console.WriteLine($"Report generated: {outputPath}");
                }
                catch (Exception writeEx)
                {
                    Console.WriteLine($"Failed to write report: {writeEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}