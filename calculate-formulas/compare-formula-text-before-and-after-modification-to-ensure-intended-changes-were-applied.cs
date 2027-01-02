using System;
using System.IO;
using Aspose.Cells;

namespace FormulaComparisonDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook file
            string workbookPath = "input.xlsx";

            // Ensure the Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook = null;

            try
            {
                if (File.Exists(workbookPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data and a formula
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";

                    // Sample values
                    sheet.Cells["A1"].PutValue(5);
                    sheet.Cells["B1"].PutValue(10);

                    // Original formula in C1: =A1+B1
                    sheet.Cells["C1"].Formula = "=A1+B1";

                    // Save the workbook for future runs
                    workbook.Save(workbookPath);
                    Console.WriteLine($"Created new workbook with sample data and saved to \"{workbookPath}\".");
                }

                // Access the worksheet and the cell containing the formula
                Worksheet worksheet = workbook.Worksheets[0];
                Cell targetCell = worksheet.Cells["C1"];

                // Capture the original formula text
                string originalFormula = targetCell.Formula;
                Console.WriteLine($"Original formula in {targetCell.Name}: \"{originalFormula}\"");

                // Define the intended modification.
                // Example: change reference from A1 to A2 (i.e., =A2+B1)
                string modifiedFormula = originalFormula.Replace("A1", "A2");

                // Apply the modification
                targetCell.Formula = modifiedFormula;
                Console.WriteLine($"Modified formula set to: \"{targetCell.Formula}\"");

                // Recalculate to ensure the workbook reflects the change
                workbook.CalculateFormula();

                // Capture the formula after modification (should be identical to modifiedFormula)
                string afterFormula = targetCell.Formula;
                Console.WriteLine($"Formula after modification in {targetCell.Name}: \"{afterFormula}\"");

                // Compare before and after
                if (originalFormula == afterFormula)
                {
                    Console.WriteLine("No change detected. The formula text before and after modification are identical.");
                }
                else
                {
                    Console.WriteLine("Change detected. The formula text has been successfully updated.");
                    Console.WriteLine($"Before: \"{originalFormula}\"");
                    Console.WriteLine($"After : \"{afterFormula}\"");
                }

                // Optionally, save the workbook with the updated formula
                string updatedPath = "output.xlsx";
                workbook.Save(updatedPath);
                Console.WriteLine($"Workbook with updated formula saved to \"{updatedPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}