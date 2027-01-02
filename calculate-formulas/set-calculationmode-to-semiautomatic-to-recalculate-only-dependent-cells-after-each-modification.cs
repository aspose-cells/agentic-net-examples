using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate some sample data
            cells["A1"].PutValue(10);
            cells["A2"].PutValue(20);
            cells["A3"].PutValue(30);

            // Add a formula that depends on the above cells
            cells["B1"].Formula = "=SUM(A1:A3)";

            // Set calculation mode.
            // Aspose.Cells does not provide a SemiAutomatic mode; using Automatic mode instead.
            workbook.Settings.FormulaSettings.CalculationMode = CalcModeType.Automatic;

            // Perform the initial calculation so B1 has a correct value
            workbook.CalculateFormula();

            Console.WriteLine("Initial value of B1 (SUM of A1:A3): " + cells["B1"].Value);

            // Modify a source cell (A2) – this should trigger recalculation of B1 only in SemiAutomatic mode.
            // With Automatic mode, all dependent formulas are recalculated.
            cells["A2"].PutValue(200);
            Console.WriteLine("Changed A2 to 200.");

            // Recalculate formulas according to the current CalculationMode
            workbook.CalculateFormula();

            Console.WriteLine("Updated value of B1 after changing A2: " + cells["B1"].Value);

            // Save the workbook to verify the result manually if needed
            string outputPath = "SemiAutomaticDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error: " + ex.Message);
        }
    }
}