using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (contains a default worksheet)
            Workbook workbook = new Workbook();

            // Recalculate all formulas to ensure values are up‑to‑date
            // (default calculation mode is Automatic, so this is optional)
            workbook.CalculateFormula();

            // Define output file path
            string outputPath = "output.xlsx";

            // Ensure the directory for the output file exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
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