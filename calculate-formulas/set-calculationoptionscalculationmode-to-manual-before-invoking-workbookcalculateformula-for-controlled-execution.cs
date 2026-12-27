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
            string inputPath = "input.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
            }
            else
            {
                workbook = new Workbook(); // creates a default workbook
            }

            // Optional: set calculation mode to Manual if the API supports it.
            // In some versions the property may be unavailable; the block is safe to ignore.
            try
            {
                // Uncomment the following line if WorkbookSettings.CalcMode is available:
                // workbook.Settings.CalcMode = CalcMode.Manual;
            }
            catch
            {
                // Ignore any errors related to unavailable CalcMode property.
            }

            // Perform formula calculation explicitly
            workbook.CalculateFormula();

            // Save the workbook after calculation
            string outputPath = "output.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}