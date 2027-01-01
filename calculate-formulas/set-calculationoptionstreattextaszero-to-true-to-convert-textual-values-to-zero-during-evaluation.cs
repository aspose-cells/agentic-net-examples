using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsCalculationOptionsDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate cells with numeric and textual values
                // A1 contains a numeric value
                worksheet.Cells["A1"].PutValue(10);
                // A2 contains a textual representation of a number
                worksheet.Cells["A2"].PutValue("20");
                // A3 contains a formula that sums the range A1:A2
                worksheet.Cells["A3"].Formula = "=SUM(A1:A2)";

                // Recalculate all formulas in the workbook
                workbook.CalculateFormula();

                // Output the result of the formula evaluation
                Console.WriteLine("Result of SUM(A1:A2) (text treated as zero): " + worksheet.Cells["A3"].StringValue);

                // Save the workbook to verify the result in Excel
                string outputPath = "CalculationOptions_TreatTextAsZero.xlsx";

                // Ensure the directory exists before saving
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
            finally
            {
                // Keep console window open if run outside of debugger
                Console.WriteLine("Press any key to exit...");
                Console.ReadKey();
            }
        }
    }
}