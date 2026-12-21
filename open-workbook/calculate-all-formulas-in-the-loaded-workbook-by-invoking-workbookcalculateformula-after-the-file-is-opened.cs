// Title: C# example to calculate all formulas in an Excel workbook and save the evaluated workbook with Aspose.Cells
// Common Searches: how to evaluate every formula in an Excel file using Aspose.Cells for .NET | C# code to run Workbook.CalculateFormula and export results to a new .xlsx | retrieve and display formula values after calculation with Aspose.Cells | save a workbook with calculated values after calling CalculateFormula in C# | list cells that contain formulas before evaluating them with Aspose.Cells
// Tags: Workbook.CalculateFormula usage Aspose.Cells C# | save calculated workbook Aspose.Cells | extract evaluated cell values Aspose.Cells | enumerate formula cells before calculation Aspose.Cells | evaluate all formulas Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormulaCalculator
{
    // The sample loads an Excel workbook using Aspose.Cells, records cells that contain formulas, invokes Workbook.CalculateFormula to evaluate every formula, prints each formula with its computed result, and saves the workbook with the calculated values to a new .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsFormulaCalculator <path-to-workbook>");
                return;
            }

            string inputPath = args[0];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Keep a snapshot of cells that contain formulas before calculation
                var formulaCells = new System.Collections.Generic.List<(string SheetName, string Address, string Formula)>();

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (!string.IsNullOrEmpty(cell.Formula))
                        {
                            formulaCells.Add((sheet.Name, cell.Name, cell.Formula));
                        }
                    }
                }

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Output the results of the previously identified formula cells
                Console.WriteLine("Formula evaluation results:");
                foreach (var (sheetName, address, formula) in formulaCells)
                {
                    Cell evaluatedCell = workbook.Worksheets[sheetName].Cells[address];
                    string value = evaluatedCell.IsFormula ? evaluatedCell.StringValue : evaluatedCell.Value?.ToString() ?? "null";
                    Console.WriteLine($"Sheet: {sheetName}, Cell: {address}, Formula: {formula}, Result: {value}");
                }

                // Save the workbook with calculated values to a new file
                string directory = Path.GetDirectoryName(inputPath) ?? Environment.CurrentDirectory;
                string filenameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                string outputPath = Path.Combine(directory, $"{filenameWithoutExt}_calculated.xlsx");

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with calculated formulas saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
