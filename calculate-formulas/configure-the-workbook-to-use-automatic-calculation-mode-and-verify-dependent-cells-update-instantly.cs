// Title: Set Workbook to Automatic Calculation Mode and Confirm Real-Time Formula Updates with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set calculation mode to Automatic and read updated formula value | How to make dependent cells recalculate instantly after changing a precedent in Aspose.Cells | C# example of automatic formula evaluation without calling CalculateFormula in Aspose.Cells | Verify real-time cell updates in an Aspose.Cells workbook using CalcModeType.Automatic | Save workbook after enabling automatic calculation mode with Aspose.Cells for .NET
// Tags: automatic calculation mode Aspose.Cells C# | CalcModeType.Automatic workbook setting | real-time formula evaluation Aspose.Cells | dependent cell update without CalculateFormula | save workbook after automatic calculation Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsAutomaticCalculationDemo
{
    // The sample creates a new Workbook, sets FormulaSettings.CalculationMode to Automatic, writes values to A1 and B1, assigns a sum formula to C1, reads the cells to show immediate evaluation, changes A1, demonstrates that C1 updates instantly without an explicit CalculateFormula call, optionally calls CalculateFormula (no effect in Automatic mode), and saves the workbook as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // ------------------------------------------------------------
                // 1. Set calculation mode to Automatic
                // ------------------------------------------------------------
                // The FormulaSettings.CalculationMode property controls how formulas are evaluated.
                // Setting it to Automatic makes dependent cells recalculate instantly when a precedent changes.
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                // ------------------------------------------------------------
                // 2. Populate some cells with values and a dependent formula
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Input cells
                cells["A1"].PutValue(10);   // First operand
                cells["B1"].PutValue(20);   // Second operand

                // Dependent cell with a formula that adds A1 and B1
                cells["C1"].Formula = "=A1+B1";

                // ------------------------------------------------------------
                // 3. Verify that the formula is evaluated automatically
                // ------------------------------------------------------------
                // When the workbook is in Automatic mode, the value of C1 is calculated
                // as soon as we read it – no explicit CalculateFormula call is required.
                Console.WriteLine("Initial values:");
                Console.WriteLine($"A1 = {cells["A1"].Value}");
                Console.WriteLine($"B1 = {cells["B1"].Value}");
                Console.WriteLine($"C1 (Formula = {cells["C1"].Formula}) = {cells["C1"].Value}");

                // ------------------------------------------------------------
                // 4. Change a precedent cell and check that the dependent cell updates instantly
                // ------------------------------------------------------------
                cells["A1"].PutValue(30); // Change A1 from 10 to 30

                // Because the calculation mode is Automatic, C1 should reflect the new sum without calling CalculateFormula.
                Console.WriteLine("\nAfter changing A1 to 30:");
                Console.WriteLine($"A1 = {cells["A1"].Value}");
                Console.WriteLine($"C1 (Formula = {cells["C1"].Formula}) = {cells["C1"].Value}");

                // ------------------------------------------------------------
                // 5. (Optional) Explicit calculation – should produce the same result
                // ------------------------------------------------------------
                workbook.CalculateFormula(); // No effect in Automatic mode but safe to call
                Console.WriteLine("\nAfter explicit workbook.CalculateFormula():");
                Console.WriteLine($"C1 = {cells["C1"].Value}");

                // ------------------------------------------------------------
                // 6. Save the workbook to verify the file contains the correct values
                // ------------------------------------------------------------
                string outputPath = "AutomaticCalculationDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
