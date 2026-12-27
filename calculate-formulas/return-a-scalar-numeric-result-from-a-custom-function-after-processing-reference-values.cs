using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsExample
{
    class Program
    {
        static void Main()
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Populate some sample data in the first worksheet
                Cells cells = workbook.Worksheets[0].Cells;
                cells["A1"].PutValue(5);
                cells["A2"].PutValue(15);
                cells["A3"].PutValue(25);

                // Use a built‑in SUM formula to calculate the total of the range A1:A3
                cells["B1"].Formula = "SUM(A1:A3)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve the numeric result from the formula cell
                double result = cells["B1"].DoubleValue;

                // Define output file path
                string outputPath = "Processed.xlsx";

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath);

                // Output the result
                Console.WriteLine(result);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}