// Title: Set Aspose.Cells workbook to Automatic calculation mode and use CalculateFormula to evaluate a SUM formula in C#
// Common Searches: Aspose.Cells C# set workbook calculation mode to automatic | evaluate a formula without writing it to a cell using Aspose.Cells | retrieve result of SUM(A1:A3) with CalculateFormula in Aspose.Cells .NET | how to recalculate all formulas after changing calculation mode in Aspose.Cells | save workbook after automatic formula evaluation with Aspose.Cells C#
// Tags: automatic calculation mode setting Aspose.Cells | direct formula evaluation CalculateFormula Aspose.Cells | full workbook recalculation Aspose.Cells | retrieve cell value after calculation Aspose.Cells | export workbook with calculated results Xlsx Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new Workbook, switches its calculation mode to Automatic, fills cells A1‑A3 with numbers, assigns a SUM formula to B1, directly evaluates the same formula using CalculateFormula, triggers a full workbook recalculation, reads the computed value from B1, and saves the workbook as CalculatedResult.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is Xlsx)
            Workbook workbook = new Workbook();

            // Set the calculation mode to Automatic
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some sample data
            worksheet.Cells["A1"].PutValue(10);
            worksheet.Cells["A2"].PutValue(20);
            worksheet.Cells["A3"].PutValue(30);

            // Place a formula in B1 (optional – we will also evaluate directly)
            worksheet.Cells["B1"].Formula = "=SUM(A1:A3)";

            // Evaluate the formula directly without relying on the cell value
            object evaluatedResult = worksheet.CalculateFormula("=SUM(A1:A3)");
            Console.WriteLine($"Direct evaluation of =SUM(A1:A3): {evaluatedResult}");

            // Because the workbook is in Automatic mode, calling CalculateFormula on the workbook
            // will recalculate all formulas, including the one in B1.
            workbook.CalculateFormula();

            // Retrieve the calculated value from the cell after automatic calculation
            string cellResult = worksheet.Cells["B1"].StringValue;
            Console.WriteLine($"Calculated value stored in B1: {cellResult}");

            // Save the workbook to verify the result persists
            string outputPath = "CalculatedResult.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
