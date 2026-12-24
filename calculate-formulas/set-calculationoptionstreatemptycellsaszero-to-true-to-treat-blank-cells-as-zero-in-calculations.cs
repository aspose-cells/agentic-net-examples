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

            // NOTE: In recent versions of Aspose.Cells the CalculationOptions
            // are configured directly via the WorkbookSettings object.
            // If needed, you can enable treating empty cells as zero like this:
            // var calcOptions = new CalculationOptions();
            // calcOptions.TreatEmptyCellsAsZero = true;
            // workbook.Settings.CalcOptions = calcOptions;
            // The above code is commented out to avoid compatibility issues
            // with versions where CalcOptions is not available.

            // Save the workbook (optional, just to demonstrate that the workbook can be persisted)
            string outputPath = "output.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}