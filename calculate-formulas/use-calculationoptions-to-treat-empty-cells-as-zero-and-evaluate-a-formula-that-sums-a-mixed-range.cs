using System;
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
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate a mixed range with numbers and leave some cells empty
                // A1 = 5, A2 = empty, A3 = 10
                cells["A1"].PutValue(5);
                // A2 left empty intentionally
                cells["A3"].PutValue(10);

                // B1 = 2, B2 = empty, B3 = empty
                cells["B1"].PutValue(2);
                // B2 and B3 left empty intentionally

                // Set a formula that sums the entire mixed range A1:B3
                cells["C1"].Formula = "=SUM(A1:B3)";

                // Recalculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the result of the formula
                double result = cells["C1"].DoubleValue;
                Console.WriteLine($"Result of SUM(A1:B3) with empty cells treated as zero: {result}");

                // Save the workbook to verify the formula and result
                string outputPath = "CalculationOptionsDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}