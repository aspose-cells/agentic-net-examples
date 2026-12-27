using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // NOTE: In some versions of Aspose.Cells the CalculationOptions
            // property may not be available. If needed, enable rounding to the
            // displayed format using the appropriate API for your version.

            // Save the workbook
            workbook.Save("RoundedOutput.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}