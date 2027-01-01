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

            // Optional: configure iterative calculation if supported by your Aspose.Cells version
            // Uncomment the following lines if the properties are available
            // workbook.Settings.EnableIterativeCalculation = true;
            // workbook.Settings.MaxIterations = 100;
            // workbook.Settings.IterationPrecision = 0.001;

            // Define output path
            string outputPath = "output.xlsx";

            // Ensure the output directory exists
            string fullOutputPath = Path.GetFullPath(outputPath);
            string outputDir = Path.GetDirectoryName(fullOutputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(fullOutputPath);
            Console.WriteLine($"Workbook saved successfully to '{fullOutputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}