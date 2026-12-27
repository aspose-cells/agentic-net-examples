using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate cells A1 and B1 with numeric values
            sheet.Cells["A1"].PutValue(10);
            sheet.Cells["B1"].PutValue(20);

            // Set a formula that references both A1 and B1
            sheet.Cells["C1"].Formula = "=A1+B1";

            // Delete column B (index 1) – this turns the reference to B1 into #REF!
            sheet.Cells.DeleteColumn(1);

            // Configure calculation options to ignore errors such as #REF!
            CalculationOptions calcOptions = new CalculationOptions
            {
                IgnoreError = true
            };

            // Recalculate all formulas using the options that ignore errors
            workbook.CalculateFormula(calcOptions);

            // Retrieve the evaluated result from C1
            object evaluatedValue = sheet.Cells["C1"].Value;

            // Write the evaluated result back to the cell (optional, just to store the value)
            sheet.Cells["C1"].PutValue(evaluatedValue);

            // Save the workbook to verify the result
            workbook.Save("Result.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}