// Title: Set workbook calculation mode to Automatic after merging cells to instantly refresh dependent formulas with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set calculation mode to automatic after merging a range | How to recalculate formulas automatically after cell merge using Aspose.Cells .NET | Force immediate formula update after merging cells in an Aspose.Cells workbook | Enable automatic formula calculation after worksheet merge in C# Aspose.Cells | Aspose.Cells merge cells and refresh dependent formulas without manual calculate
// Tags: Workbook.Settings.FormulaSettings.CalculationMode automatic | merge cells trigger formula recalculation Aspose.Cells | CalculateFormula method after cell merge | Aspose.Cells automatic formula update after merge | C# Aspose.Cells merged range formula refresh

using System;
using Aspose.Cells;

namespace AsposeCellsMergeAutoCalc
{
    // The example creates a workbook, populates cells, adds formulas that depend on a range to be merged, merges A1:A2, sets the workbook's FormulaSettings.CalculationMode to Automatic, forces a calculation with CalculateFormula, outputs the updated results, and saves the file as MergedAutoCalc.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some data
                // A1 will be merged later and used in a formula
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["B1"].PutValue(5);
                sheet.Cells["B2"].PutValue(15);

                // Add a formula that depends on the cells that will be merged
                // For example, sum of A1:A2 (which will become a merged range)
                sheet.Cells["C1"].Formula = "=SUM(A1:A2)";

                // Add another formula that references the merged range directly
                sheet.Cells["C2"].Formula = "=A1 * 2";

                // Perform the merge (merge A1:A2)
                sheet.Cells.Merge(0, 0, 2, 1); // rows:0-1, columns:0-0 (A1:A2)

                // Ensure the workbook calculation mode is set to Automatic
                // This will make dependent formulas recalculate immediately after changes
                workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

                // Force a calculation to update formulas after the merge
                workbook.CalculateFormula();

                // Output the results to console
                Console.WriteLine("After merging and automatic calculation:");
                Console.WriteLine($"C1 (SUM of merged A1:A2): {sheet.Cells["C1"].StringValue}");
                Console.WriteLine($"C2 (A1 * 2): {sheet.Cells["C2"].StringValue}");

                // Save the workbook to verify the result
                string outputPath = "MergedAutoCalc.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
