using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaTextExtractor
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// </summary>
        static void Main(string[] args)
        {
            // Path to the source workbook. Adjust as needed.
            const string inputPath = "input.xlsx";

            // Path where the extracted formulas will be saved.
            const string outputPath = "extracted_formulas.txt";

            // Define the range to analyse. Change the addresses to suit your scenario.
            const string startCell = "A1";
            const string endCell   = "C10";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Use the first worksheet (index 0). Adjust if you need a different sheet.
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Create a CellArea representing the target range.
                CellArea area = CellArea.CreateCellArea(startCell, endCell);

                // Prepare a list to hold the extracted formula information.
                List<string> extractedFormulas = new List<string>();

                // Iterate over each cell in the defined area.
                for (int row = area.StartRow; row <= area.EndRow; row++)
                {
                    for (int col = area.StartColumn; col <= area.EndColumn; col++)
                    {
                        Cell cell = cells[row, col];

                        // Only process cells that actually contain a formula.
                        // The IsFormula property returns true if the cell's content is a formula.
                        if (cell.IsFormula)
                        {
                            // The Formula property returns the formula text exactly as stored (including the leading '=').
                            string formulaText = cell.Formula;

                            // Cell.Name gives the address in A1 notation (e.g., "B5").
                            string cellAddress = cell.Name;

                            // Store the result in a readable format.
                            extractedFormulas.Add($"{cellAddress}: {formulaText}");
                        }
                    }
                }

                // Output the results to the console.
                Console.WriteLine("Extracted formulas:");
                foreach (string line in extractedFormulas)
                {
                    Console.WriteLine(line);
                }

                // Write the results to a text file for bulk analysis.
                File.WriteAllLines(outputPath, extractedFormulas);
                Console.WriteLine($"\nFormula extraction completed. Results saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display them.
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}