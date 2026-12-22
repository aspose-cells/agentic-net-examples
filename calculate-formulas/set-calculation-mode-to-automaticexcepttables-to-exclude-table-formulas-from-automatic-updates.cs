using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing file if needed)
            Workbook workbook = new Workbook();

            // The default calculation mode is Automatic.
            // If the CalcMode property is available in the used version, it can be set as shown below:
            // workbook.Settings.CalcMode = CalculationMode.Automatic;

            // Define the output file path
            string outputPath = "Result.xlsx";

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}