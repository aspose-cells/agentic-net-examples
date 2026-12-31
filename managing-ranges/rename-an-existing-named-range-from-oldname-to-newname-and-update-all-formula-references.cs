using System;
using System.IO;
using Aspose.Cells;

namespace RenameNamedRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            // Optional: allow overriding via command‑line arguments
            if (args.Length >= 1)
                inputPath = args[0];
            if (args.Length >= 2)
                outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // The old and new names of the range
                const string oldName = "OldName";
                const string newName = "NewName";

                // Locate the named range
                Name namedRange = null;
                foreach (Name n in workbook.Worksheets.Names)
                {
                    if (string.Equals(n.Text, oldName, StringComparison.OrdinalIgnoreCase))
                    {
                        namedRange = n;
                        break;
                    }
                }

                if (namedRange == null)
                {
                    Console.WriteLine($"Error: Named range \"{oldName}\" was not found in the workbook.");
                    return;
                }

                // Rename the range
                namedRange.Text = newName;
                Console.WriteLine($"Named range \"{oldName}\" successfully renamed to \"{newName}\".");

                // Update all formula references that still contain the old name.
                // Although renaming a Name object usually updates formulas automatically,
                // we perform a safety pass to replace any lingering references.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    foreach (Cell cell in cells)
                    {
                        if (cell.IsFormula)
                        {
                            string formula = cell.Formula;
                            if (formula != null && formula.IndexOf(oldName, StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                string updatedFormula = formula.Replace(oldName, newName, StringComparison.OrdinalIgnoreCase);
                                if (!formula.Equals(updatedFormula, StringComparison.Ordinal))
                                {
                                    cell.Formula = updatedFormula;
                                    Console.WriteLine($"Updated formula in sheet \"{sheet.Name}\" cell {cell.Name}: {updatedFormula}");
                                }
                            }
                        }
                    }
                }

                // Recalculate all formulas to ensure consistency
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}