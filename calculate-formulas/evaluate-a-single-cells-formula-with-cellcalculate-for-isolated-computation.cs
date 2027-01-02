using System;
using Aspose.Cells;

namespace SingleCellFormulaEvaluation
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

                // Populate some data cells
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);

                // Set a formula in a single cell that we want to evaluate in isolation
                // Example: sum of A1:A3
                Cell formulaCell = worksheet.Cells["B1"];
                formulaCell.Formula = "=SUM(A1:A3)";

                // Evaluate the formula using Worksheet.CalculateFormula which returns the result
                CalculationOptions calcOptions = new CalculationOptions();
                object calculatedResult = worksheet.CalculateFormula(formulaCell.Formula, calcOptions);

                // Display the result
                Console.WriteLine($"Calculated result of cell B1 ({formulaCell.Formula}): {calculatedResult}");

                // Optionally, write the calculated value back to the cell
                formulaCell.PutValue(calculatedResult);

                // Save the workbook to verify the result visually (optional)
                string outputPath = "SingleCellCalculation.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during formula evaluation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}