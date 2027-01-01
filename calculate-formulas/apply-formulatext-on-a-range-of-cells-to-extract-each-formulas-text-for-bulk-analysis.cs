// Title: Extract and save Excel formula strings from a specific cell range using Aspose.Cells for .NET (C#)
// Common Searches: how to get formula text from a range of cells with Aspose.Cells C# | Aspose.Cells iterate over worksheet cells and retrieve formulas in .NET | C# export Excel formulas to a text file using Aspose.Cells | read cell.Formula property for multiple sheets Aspose.Cells example | bulk extract formulas from A1:C10 range Aspose.Cells C# code
// Tags: Aspose.Cells extract cell formulas .NET | bulk formula extraction from Excel range C# | save extracted formulas to text file Aspose.Cells | iterate worksheets cell area Aspose.Cells | cell.Formula property usage Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace FormulaTextExtractor
{
    // The sample loads an Excel workbook, defines a cell area (e.g., A1:C10), loops through every worksheet and each cell in that area, checks the Cell.Formula property for formulas, records the sheet name, cell address, and formula text, prints the list to the console, and writes the results to a text file for bulk analysis.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Adjust as needed.
            string inputPath = "input.xlsx";

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" was not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Prepare a list to hold extracted formula information.
                List<string> extractedFormulas = new List<string>();

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Define the range you want to analyze.
                    // Example: A1:C10 – modify as required.
                    string startCell = "A1";
                    string endCell = "C10";

                    // Create a CellArea representing the range.
                    CellArea area = CellArea.CreateCellArea(startCell, endCell);

                    // Loop through each cell in the defined area.
                    for (int row = area.StartRow; row <= area.EndRow; row++)
                    {
                        for (int col = area.StartColumn; col <= area.EndColumn; col++)
                        {
                            // Retrieve the cell.
                            Cell cell = sheet.Cells[row, col];

                            // Check if the cell contains a formula.
                            // A formula string always begins with '=' according to Aspose.Cells documentation.
                            if (!string.IsNullOrEmpty(cell.Formula) && cell.Formula.StartsWith("="))
                            {
                                // Build a readable identifier for the cell (e.g., Sheet1!B2).
                                string cellName = $"{sheet.Name}!{cell.Name}";

                                // Store the formula text.
                                extractedFormulas.Add($"{cellName}: {cell.Formula}");
                            }
                        }
                    }
                }

                // Output results to console.
                Console.WriteLine("Extracted Formulas:");
                foreach (string line in extractedFormulas)
                {
                    Console.WriteLine(line);
                }

                // Optionally, write the results to a text file for bulk analysis.
                string outputPath = "extracted_formulas.txt";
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
