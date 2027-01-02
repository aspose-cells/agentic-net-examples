using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace CircularReferenceDetection
{
    class Program
    {
        static void Main()
        {
            const string inputPath = "input.xlsx";

            // Verify that the input file exists before attempting to load it.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            Workbook workbook;
            try
            {
                // Load the workbook.
                workbook = new Workbook(inputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Perform formula calculation.
            // Any circular reference will cause a CellsException which we catch below.
            try
            {
                workbook.CalculateFormula();
                Console.WriteLine("Formula calculation completed.");
            }
            catch (CellsException ex)
            {
                // Aspose.Cells may throw an exception for unresolvable circular references.
                Console.WriteLine($"Calculation exception: {ex.Message}");
            }

            // Scan all cells for error values (e.g., #REF! caused by circular references).
            List<string> cellsWithError = new List<string>();
            try
            {
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (cell.Type == CellValueType.IsError)
                        {
                            // Record the address of any cell that contains an error.
                            cellsWithError.Add($"{sheet.Name}!{cell.Name}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while scanning cells: {ex.Message}");
            }

            if (cellsWithError.Count > 0)
            {
                Console.WriteLine("Cells reporting errors (possible circular references):");
                foreach (string addr in cellsWithError)
                {
                    Console.WriteLine($"  {addr}");
                }
            }
            else
            {
                Console.WriteLine("No error cells detected after calculation.");
            }

            // Save the workbook (optional – you may want to keep the calculated results).
            const string outputPath = "output.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}