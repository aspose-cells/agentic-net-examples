// Title: Evaluate a single cell formula with Cell.Calculate in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells calculate only one cell formula without full workbook recalculation | how to use Cell.Calculate method to evaluate a SUM formula in a specific cell | Aspose.Cells calculate a single cell value programmatically in .NET | example of using CalculationOptions with Cell.Calculate in C# | retrieve calculated result of a cell after Cell.Calculate in Aspose.Cells
// Tags: Cell.Calculate single cell evaluation | Aspose.Cells formula calculation C# | CalculationOptions parameter usage Aspose.Cells | evaluate SUM formula in Excel cell with Aspose.Cells | save workbook after cell calculation Aspose.Cells

using System;
using Aspose.Cells;

namespace CellCalculateDemo
{
    // The example creates a workbook, fills cells A1‑A3 with numbers, sets a SUM formula in B1, and then calls Cell.Calculate with a CalculationOptions object to compute only B1's result. It retrieves the calculated value, prints it, and saves the workbook as CellCalculateResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // 2. Populate sample data.
                cells["A1"].PutValue(10);
                cells["A2"].PutValue(20);
                cells["A3"].PutValue(30);

                // 3. Set a formula in B1.
                cells["B1"].Formula = "=SUM(A1:A3)";

                // 4. Evaluate the formula only for B1 using Cell.Calculate().
                Cell formulaCell = cells["B1"];
                CalculationOptions calcOptions = new CalculationOptions(); // required options parameter
                formulaCell.Calculate(calcOptions); // performs calculation and updates the cell value

                // Retrieve the calculated result from the cell.
                object result = formulaCell.Value;

                // 5. Output the result.
                Console.WriteLine("Result of formula '{0}' evaluated with Cell.Calculate(): {1}",
                                  formulaCell.Formula, result);

                // 6. Save the workbook to verify the calculated value is stored.
                workbook.Save("CellCalculateResult.xlsx", SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved as 'CellCalculateResult.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
