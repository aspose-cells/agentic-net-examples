using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Path to an optional input workbook
            const string inputPath = "input.xlsx";

            // Load existing workbook if it exists; otherwise create a new one
            Workbook workbook = File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

            // Set calculation mode to SemiAutomatic if the API supports it.
            // In some older Aspose.Cells versions the CalcMode property may not be available.
            // Uncomment the following line if your version includes WorkbookSettings.CalcMode.
            // workbook.Settings.CalcMode = CalculationMode.SemiAutomatic;

            // Save the workbook
            const string outputPath = "output.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}