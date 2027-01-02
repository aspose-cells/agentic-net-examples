using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculationModeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (in-memory)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);

                // Add a formula that sums the three values
                worksheet.Cells["B1"].Formula = "=SUM(A1:A3)";

                // Create calculation options (Recursive = true ensures dependent worksheets are calculated)
                CalculationOptions calcOptions = new CalculationOptions
                {
                    Recursive = true
                };

                // At this point the formula has not been evaluated because we haven't triggered calculation yet.
                Console.WriteLine("Before manual calculation:");
                Console.WriteLine($"B1 (Formula): {worksheet.Cells["B1"].Formula}");
                Console.WriteLine($"B1 (Value): {worksheet.Cells["B1"].StringValue}"); // Expected to be empty

                // Perform manual calculation using the specified options
                workbook.CalculateFormula(calcOptions);

                // After calculation, the result should be available
                Console.WriteLine("\nAfter manual calculation:");
                Console.WriteLine($"B1 (Value): {worksheet.Cells["B1"].StringValue}");

                // Save the workbook to verify the result visually (optional)
                string outputPath = "ManualCalculationDemo.xlsx";

                try
                {
                    // Ensure the directory exists
                    string directory = Path.GetDirectoryName(outputPath);
                    if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                    {
                        Directory.CreateDirectory(directory);
                    }

                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"\nWorkbook saved to: {outputPath}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving the workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}