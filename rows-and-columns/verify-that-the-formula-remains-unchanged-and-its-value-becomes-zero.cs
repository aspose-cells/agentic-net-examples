// Title: Check that a cell formula remains unchanged while its calculated value becomes zero after modifying dependent cells using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# verify that a formula string does not change after workbook recalculation | How to ensure a cell formula stays the same while its value updates to zero in Aspose.Cells | C# Aspose.Cells set source cells to zero and test resulting cell value | Validate formula integrity after updating dependent cells with Aspose.Cells .NET | Aspose.Cells recalculate workbook and confirm B1 formula =A1+A2 remains unchanged
// Tags: formula string unchanged verification Aspose.Cells | cell value zero after dependent cells update .NET | workbook recalculation validation C# | Aspose.Cells formula integrity check | export verification result to XLSX Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsFormulaVerification
{
    // The example creates a workbook, assigns non‑zero values to A1 and A2, sets the formula "=A1+A2" in B1, calculates the sheet, records the original formula and value, then changes A1 and A2 to zero, recalculates, and confirms that the formula text stays "=A1+A2" while the evaluated value in B1 becomes zero, outputting pass/fail results and saving the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Initialize cells A1 and A2 with non‑zero values
                sheet.Cells["A1"].PutValue(5);
                sheet.Cells["A2"].PutValue(10);

                // Set a formula in B1 that depends on A1 and A2
                Cell formulaCell = sheet.Cells["B1"];
                formulaCell.Formula = "=A1+A2";

                // Calculate the workbook to evaluate the formula
                workbook.CalculateFormula();

                // Capture initial state
                string initialFormula = formulaCell.Formula;
                double initialValue = formulaCell.DoubleValue;

                Console.WriteLine("Initial state:");
                Console.WriteLine($"Formula in B1: {initialFormula}");
                Console.WriteLine($"Calculated value in B1: {initialValue}");

                // Verify that the formula string is as expected
                if (initialFormula != "=A1+A2")
                {
                    Console.WriteLine("ERROR: Formula string was altered unexpectedly.");
                }

                // Change the referenced cells to zero
                sheet.Cells["A1"].PutValue(0);
                sheet.Cells["A2"].PutValue(0);

                // Recalculate the workbook after the change
                workbook.CalculateFormula();

                // Capture final state
                string finalFormula = formulaCell.Formula;
                double finalValue = formulaCell.DoubleValue;

                Console.WriteLine("\nAfter setting A1 and A2 to zero:");
                Console.WriteLine($"Formula in B1: {finalFormula}");
                Console.WriteLine($"Calculated value in B1: {finalValue}");

                // Verify that the formula remained unchanged
                bool formulaUnchanged = finalFormula == initialFormula;
                // Verify that the value became zero (allowing a tiny tolerance for floating‑point arithmetic)
                bool valueIsZero = Math.Abs(finalValue) < 1e-12;

                Console.WriteLine("\nVerification results:");
                Console.WriteLine($"Formula unchanged: {(formulaUnchanged ? "PASS" : "FAIL")}");
                Console.WriteLine($"Value is zero: {(valueIsZero ? "PASS" : "FAIL")}");

                // Optionally, save the workbook for manual inspection
                workbook.Save("FormulaVerificationResult.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
