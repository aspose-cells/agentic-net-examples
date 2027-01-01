using System;
using Aspose.Cells;

namespace AsposeCellsSharedFormulaDemo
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

                // Populate sample data in columns A and B (rows 2 to 5)
                // Row indices are zero‑based, so row 1 corresponds to Excel row 2
                int startRow = 1; // Excel row 2
                int endRow = 4;   // Excel row 5
                for (int i = startRow; i <= endRow; i++)
                {
                    // Column A values: 1, 2, 3, 4
                    cells[i, 0].PutValue(i - startRow + 1);
                    // Column B values: 10, 20, 30, 40
                    cells[i, 1].PutValue((i - startRow + 1) * 10);
                }

                // Apply a shared formula to range C2:C5 (column index 2)
                // The formula for the first cell (C2) is "=A2+B2"
                // Aspose.Cells will automatically adjust the references for the rest of the range
                string sharedFormula = "=A2+B2";
                int firstRow = startRow;   // 1 (C2)
                int firstColumn = 2;       // Column C

                // SetSharedFormula overload in recent Aspose.Cells versions expects
                // (string formula, int firstRow, int firstColumn, bool isRowAbsolute, bool isColumnAbsolute)
                // Using 'true' for both flags to indicate relative references.
                Cell firstCell = cells[firstRow, firstColumn];
                firstCell.SetSharedFormula(sharedFormula, firstRow, firstColumn, true, true);

                // Force calculation of all formulas in the workbook
                workbook.CalculateFormula();

                // Validate the calculated results
                bool allCorrect = true;
                Console.WriteLine("Validating shared formula results:");
                for (int i = startRow; i <= endRow; i++)
                {
                    double a = cells[i, 0].DoubleValue;
                    double b = cells[i, 1].DoubleValue;
                    double expected = a + b;
                    double actual = cells[i, 2].DoubleValue; // Column C

                    Console.WriteLine($"Row {i + 1}: A={a}, B={b}, C (Formula)={actual}, Expected={expected}");

                    if (Math.Abs(actual - expected) > 1e-9)
                    {
                        allCorrect = false;
                        Console.WriteLine($"  -> MISMATCH at row {i + 1}");
                    }
                }

                Console.WriteLine(allCorrect
                    ? "All shared formula calculations are correct."
                    : "There were mismatches in the shared formula calculations.");

                // Save the workbook for visual inspection (optional)
                string outputPath = "SharedFormulaDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}