// Title: Detect and compare changes to a cell formula in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to check if a cell formula was modified with Aspose.Cells in C# | compare original and updated formula text in Aspose.Cells .NET | detect formula change before recalculating workbook using Aspose.Cells | retrieve previous formula string after editing a cell in Aspose.Cells | verify Excel cell formula update programmatically with Aspose.Cells
// Tags: Aspose.Cells formula change detection | C# compare cell formula strings | Aspose.Cells recalculate workbook after formula edit | Excel formula modification tracking with Aspose.Cells | Aspose.Cells GetFormula property usage

using System;
using Aspose.Cells;

// The example creates a workbook, assigns a formula to a cell, captures the original formula text, modifies the formula, compares the original and modified formula strings, recalculates the workbook to apply the change, outputs the new calculated value, and saves the file for verification.
class Program
{
    static void Main()
    {
        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // Populate some cells with numeric values
        worksheet.Cells["A1"].PutValue(5);
        worksheet.Cells["A2"].PutValue(10);
        worksheet.Cells["A3"].PutValue(20); // Additional cell for the modified formula

        // Set an initial formula in B1
        Cell targetCell = worksheet.Cells["B1"];
        targetCell.Formula = "=A1+A2";

        // Capture the original formula text
        string originalFormula = targetCell.Formula;
        Console.WriteLine($"Original formula: {originalFormula}");

        // Modify the formula (change reference from A2 to A3)
        targetCell.Formula = "=A1+A3";

        // Capture the modified formula text
        string modifiedFormula = targetCell.Formula;
        Console.WriteLine($"Modified formula: {modifiedFormula}");

        // Compare the two formulas
        bool formulaChanged = !string.Equals(originalFormula, modifiedFormula, StringComparison.Ordinal);
        Console.WriteLine($"Formula changed: {formulaChanged}");

        // Recalculate all formulas to reflect the change
        workbook.CalculateFormula();

        // Output the calculated value of the target cell
        Console.WriteLine($"Calculated value after modification: {targetCell.Value}");

        // Save the workbook for manual verification if needed
        workbook.Save("FormulaComparisonDemo.xlsx");
    }
}
