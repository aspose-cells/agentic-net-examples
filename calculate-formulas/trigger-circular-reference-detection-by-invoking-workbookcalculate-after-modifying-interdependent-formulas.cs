// Title: Trigger circular reference detection by calculating interdependent formulas with Aspose.Cells in C#
// Common Searches: how to detect circular references when using Workbook.CalculateFormula in C# | Aspose.Cells example for handling circular reference exception during calculation | C# code to set up inter‑sheet formulas that cause a circular reference in Aspose.Cells | catch CellsException for circular reference errors in Aspose.Cells workbook calculation | save an Aspose.Cells workbook after triggering formula calculation error
// Tags: Workbook.CalculateFormula circular reference detection | Aspose.Cells interdependent worksheet formulas | C# CellsException handling for circular references | saving workbook after formula calculation Aspose.Cells | Excel circular reference detection Aspose.Cells C#

using System;
using Aspose.Cells;

namespace CircularReferenceDemo
{
    // The sample creates a workbook with two worksheets, assigns A1 on each sheet to reference the other's A1, then invokes Workbook.CalculateFormula which automatically detects the circular reference and throws a CellsException that is caught and reported; finally the workbook is saved as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the default worksheet (Sheet1) and rename it
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "Sheet1";

            // Add a second worksheet (Sheet2) and rename it
            int sheet2Index = workbook.Worksheets.Add();
            Worksheet sheet2 = workbook.Worksheets[sheet2Index];
            sheet2.Name = "Sheet2";

            // ------------------------------------------------------------
            // Set up inter‑dependent formulas that create a circular reference:
            //   Sheet1!A1 = =Sheet2!A1
            //   Sheet2!A1 = =Sheet1!A1
            // ------------------------------------------------------------
            sheet1.Cells["A1"].Formula = "=Sheet2!A1";
            sheet2.Cells["A1"].Formula = "=Sheet1!A1";

            // By default Aspose.Cells detects circular references.
            // No additional settings are required for this demo.

            Console.WriteLine("Formulas set. Attempting to calculate the workbook...");

            try
            {
                // Trigger calculation of all formulas in the workbook.
                // This call will detect the circular reference and throw an exception.
                workbook.CalculateFormula();

                // If no exception is thrown, display the calculated values (unexpected).
                Console.WriteLine("Calculation completed without detecting a circular reference (unexpected).");
                Console.WriteLine($"Sheet1!A1 = {sheet1.Cells["A1"].Value}");
                Console.WriteLine($"Sheet2!A1 = {sheet2.Cells["A1"].Value}");
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws CellsException for calculation errors.
                Console.WriteLine("Circular reference detected during calculation.");
                Console.WriteLine($"Message: {ex.Message}");
            }
            catch (Exception ex)
            {
                // Catch any other unexpected exceptions.
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }

            // Optionally, save the workbook to inspect the formulas (no calculation performed).
            try
            {
                string outPath = "CircularReferenceDemo.xlsx";
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}
