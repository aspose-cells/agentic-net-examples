using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();

            // ----- Bulk updates start -----
            Worksheet sheet = workbook.Worksheets[0];

            // Example bulk update: fill a range with values
            for (int row = 0; row < 1000; row++)
            {
                for (int col = 0; col < 10; col++)
                {
                    sheet.Cells[row, col].PutValue(row + col);
                }
            }
            // ----- Bulk updates end -----

            // Perform a single calculation after all updates
            workbook.CalculateFormula();

            // Save the workbook
            workbook.Save("output.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}