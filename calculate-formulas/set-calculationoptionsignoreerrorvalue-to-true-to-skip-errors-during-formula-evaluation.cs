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

            // Add a formula that would normally cause an error (division by zero)
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Cells["A1"].PutValue(0);
            sheet.Cells["A2"].Formula = "=1/A1"; // Results in #DIV/0! error

            // Recalculate all formulas (errors are kept as error values, no exception is thrown)
            workbook.CalculateFormula();

            // Define output path and ensure the directory exists
            string outputPath = "Result.xlsx";
            string outputDir = Path.GetDirectoryName(outputPath);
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
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}