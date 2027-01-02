using System;
using Aspose.Cells;

namespace CellCalculateDemo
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

                // Populate some data that the formula will use
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);

                // Set a formula in cell B1 that sums the range A1:A3
                Cell formulaCell = worksheet.Cells["B1"];
                formulaCell.Formula = "=SUM(A1:A3)";

                // Create calculation options (default settings)
                CalculationOptions calcOptions = new CalculationOptions();

                // Calculate the formula in the single cell (independent of the workbook)
                formulaCell.Calculate(calcOptions);

                // Retrieve the calculated result from the cell
                object result = formulaCell.Value;

                // Display the result
                Console.WriteLine($"The result of the formula '{formulaCell.Formula}' is: {result}");

                // Optionally, save the workbook to verify the formula is stored correctly
                string outputPath = "CellCalculateResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – do not hide failures
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}