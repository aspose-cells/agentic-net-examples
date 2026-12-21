// Title: How to apply a shared array formula to a 2x2 range and verify each cell’s sum using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells SetArrayFormula matrix range example | verify each cell value after applying shared array formula Aspose.Cells | calculate sum of A1:B2 with shared array formula in Aspose.Cells | use Workbook.CalculateFormula after SetArrayFormula in C# | save workbook as XLSX after applying shared array formula Aspose.Cells
// Tags: SetArrayFormula shared array C# | Aspose.Cells matrix range formula | Workbook.CalculateFormula usage | cell value verification after array formula | save workbook XLSX Aspose.Cells

using System;
using Aspose.Cells;

namespace SharedArrayFormulaDemo
{
    // The C# sample creates a new Workbook, populates A1:B2 with numeric data, sets a shared array formula '=SUM(A1:B2)' on the 2x2 range C1:D2 using SetArrayFormula, forces recalculation with Workbook.CalculateFormula, iterates through each cell in C1:D2 to confirm the value equals the expected sum (10), logs any mismatches, and saves the result as SharedArrayFormulaDemo.xlsx.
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

                // 2. Populate source data (A1:B2) that will be aggregated.
                //    A1 = 1, B1 = 2
                //    A2 = 3, B2 = 4
                cells["A1"].PutValue(1);
                cells["B1"].PutValue(2);
                cells["A2"].PutValue(3);
                cells["B2"].PutValue(4);

                // 3. Define the expected aggregate result.
                double expectedSum = 1 + 2 + 3 + 4; // 10

                // 4. Apply a shared (array) formula to a 2x2 matrix range C1:D2.
                //    The first cell of the range (C1) receives the array formula.
                //    SetArrayFormula(string formula, int rowCount, int columnCount)
                //    The formula must start with '='.
                Cell firstArrayCell = cells["C1"];
                firstArrayCell.SetArrayFormula("=SUM(A1:B2)", 2, 2);

                // 5. Force calculation of all formulas (including the array formula).
                workbook.CalculateFormula();

                // 6. Verify that each cell in the target range returns the correct aggregate value.
                bool allCorrect = true;
                for (int row = 0; row < 2; row++)          // rows 0 (C1) and 1 (C2)
                {
                    for (int col = 2; col < 4; col++)      // columns 2 (C) and 3 (D)
                    {
                        Cell c = cells[row, col];
                        double actual = c.DoubleValue;
                        if (Math.Abs(actual - expectedSum) > 1e-9)
                        {
                            allCorrect = false;
                            Console.WriteLine($"Mismatch at {c.Name}: expected {expectedSum}, got {actual}");
                        }
                        else
                        {
                            Console.WriteLine($"Cell {c.Name} correctly contains {actual}");
                        }
                    }
                }

                if (allCorrect)
                {
                    Console.WriteLine("All cells in the shared array formula range contain the correct aggregate value.");
                }
                else
                {
                    Console.WriteLine("One or more cells did not contain the expected value.");
                }

                // 7. Optionally, save the workbook to inspect the result in Excel.
                workbook.Save("SharedArrayFormulaDemo.xlsx", SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
