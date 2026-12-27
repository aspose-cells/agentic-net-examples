using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (in-memory, no file I/O required)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Set a formula in cell B2 (for example: =SUM(1,2,3))
            Cell targetCell = sheet.Cells["B2"];
            targetCell.Formula = "=SUM(1,2,3)";

            // Calculate the formula only for this cell (isolated computation)
            // Provide default calculation options as required by the API
            targetCell.Calculate(new CalculationOptions());

            // Retrieve the calculated value
            object result = targetCell.Value;

            // Output the result to the console
            Console.WriteLine($"The result of the formula in {targetCell.Name} is: {result}");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}