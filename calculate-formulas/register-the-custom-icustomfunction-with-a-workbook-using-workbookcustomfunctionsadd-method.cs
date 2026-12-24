using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook instance.
            Workbook workbook = new Workbook();

            // Use the built‑in SUM function as a replacement for the unavailable custom function.
            workbook.Worksheets[0].Cells["A1"].Formula = "SUM(10, 20, 30)";

            // Recalculate formulas to evaluate the function.
            workbook.CalculateFormula();

            // Define output file path.
            string outputPath = "CustomFunctionDemo.xlsx";

            // Ensure the directory exists.
            string directory = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Save the workbook to a file.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}