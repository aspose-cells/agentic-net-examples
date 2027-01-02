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

                // Populate a mixed range with numbers and empty cells
                // Row 1
                cells["A1"].PutValue(10);   // numeric
                cells["B1"].PutValue(5);    // numeric

                // Row 2
                cells["A2"].PutValue(20);   // numeric
                // B2 left empty intentionally

                // Row 3
                // A3 left empty intentionally
                cells["B3"].PutValue(15);   // numeric

                // Set a formula that sums the mixed range A1:B3
                cells["C1"].Formula = "SUM(A1:B3)";

                // Recalculate all formulas (empty cells are treated as zero by default for SUM)
                workbook.CalculateFormula();

                // Retrieve and display the result of the formula
                Console.WriteLine("Result of SUM(A1:B3) with empty cells treated as zero: " + cells["C1"].Value);

                // Save the workbook to verify the result in Excel (optional)
                string outputPath = "CalculationOptionsResult.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}