using System;
using Aspose.Cells;

class MinIfsValidation
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data
            // Column A: Values to evaluate
            // Column B: Criteria range
            double[] values = { 10, 5, 8, 3, 12 };
            string[] criteria = { "X", "Y", "X", "Y", "X" };

            for (int i = 0; i < values.Length; i++)
            {
                // A2:A6 -> values
                sheet.Cells[i + 1, 0].PutValue(values[i]);
                // B2:B6 -> criteria
                sheet.Cells[i + 1, 1].PutValue(criteria[i]);
            }

            // Insert MINIFS formula to find minimum value where criteria = "X"
            // Formula: =MINIFS(A2:A6, B2:B6, "X")
            Cell formulaCell = sheet.Cells["D2"];
            formulaCell.Formula = "=MINIFS(A2:A6,B2:B6,\"X\")";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Retrieve the calculated result
            double result = formulaCell.DoubleValue;

            // Expected minimum value for criteria "X" is 8 (values 10,8,12 -> min 8)
            double expected = 8;

            // Validate the result
            if (Math.Abs(result - expected) < 1e-9)
            {
                Console.WriteLine("MINIFS validation passed. Result: " + result);
            }
            else
            {
                Console.WriteLine($"MINIFS validation failed. Expected: {expected}, Got: {result}");
            }

            // Optionally, save the workbook for inspection
            workbook.Save("MinIfsValidation.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}