using System;
using System.IO;
using Aspose.Cells;

namespace RemoveExternalReferences
{
    class Program
    {
        /// <summary>
        /// Entry point. Expects two arguments:
        ///   1. Path to the source workbook (any format supported by Aspose.Cells)
        ///   2. Path where the cleaned workbook will be saved
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: RemoveExternalReferences <sourceWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string sourcePath = args[0];
            string outputPath = args[1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);

                // Ensure all formulas are calculated before we start stripping them
                workbook.CalculateFormula();

                // Iterate through every worksheet and every cell
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;

                    // Use the cell iterator for performance
                    foreach (Cell cell in cells)
                    {
                        // Skip cells without a formula
                        if (string.IsNullOrEmpty(cell.Formula))
                            continue;

                        // Detect external reference patterns.
                        // Typical external reference looks like: ='[Book1.xlsx]Sheet1'!A1
                        // It contains both '[' and ']'. This simple heuristic works for most cases.
                        if (cell.Formula.Contains("[") && cell.Formula.Contains("]"))
                        {
                            // Replace the formula with its current calculated value.
                            // If the cell is not yet calculated, Value will be null; in that case we keep it empty.
                            object calculatedValue = cell.Value;
                            cell.PutValue(calculatedValue);
                            Console.WriteLine($"Removed external reference from {sheet.Name}!{cell.Name}");
                        }
                    }
                }

                // Remove any lingering external link objects from the workbook (if the API version supports it)
                // The method is available in recent Aspose.Cells releases.
                // If the method does not exist in the referenced version, this line will cause a compile‑time error,
                // which signals that the library version should be upgraded.
                workbook.RemoveExternalLinks();

                // Save the cleaned workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved without external references to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}