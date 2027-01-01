using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate a large dataset with values and formulas
            for (int row = 0; row < 10000; row++)
            {
                // Simple numeric value
                sheet.Cells[row, 0].PutValue(row);

                // Formula that depends on the value in column A
                sheet.Cells[row, 1].Formula = $"=A{row + 1}*2";
            }

            // Note: EnableFastFormulaCalculation is not available in this version of Aspose.Cells.
            // The workbook will calculate formulas using the default calculation engine.

            // Recalculate all formulas in the workbook
            workbook.CalculateFormula();

            // Save the workbook
            workbook.Save("output.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}