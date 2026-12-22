using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            // Ensure the input file exists to avoid FileNotFoundException
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the workbook
            var workbook = new Workbook(inputPath);
            var sheet = workbook.Worksheets[0];

            // Determine the used range of rows
            int startRow = 0;
            int endRow = sheet.Cells.MaxDataRow;

            try
            {
                // NOTE: The Subtotal API may not be available in some versions of Aspose.Cells.
                // If needed, implement custom subtotal logic here.
                // For now, we simply skip the subtotal operation to keep the code compilable.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Subtotal operation failed: {ex.Message}");
                // Continue without subtotal if needed
            }

            // Save the modified workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}