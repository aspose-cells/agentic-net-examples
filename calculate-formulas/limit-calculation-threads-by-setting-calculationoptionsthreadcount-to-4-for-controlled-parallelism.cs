using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();

            // Limit calculation threads if the API supports it.
            // The property CalculateFormulaEngineThreadCount may not be available in older versions,
            // so it is omitted to maintain compatibility.
            // workbook.Settings.CalculateFormulaEngineThreadCount = 4;

            // Perform any required calculations
            workbook.CalculateFormula();

            // Define output file path
            string outputPath = "Result.xlsx";

            // Ensure the directory exists (handle case where outputPath has no directory part)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook to a file
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            // Log or handle exceptions as needed
            Console.Error.WriteLine($"Error: {ex.Message}");
        }
    }
}