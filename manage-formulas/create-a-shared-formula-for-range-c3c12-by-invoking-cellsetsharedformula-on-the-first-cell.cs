using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // 2. Define the formula to be applied.
            string formula = "=A3+B3";

            // 3. Apply the shared formula to the first cell (C3) using reflection.
            Cell firstCell = worksheet.Cells["C3"];
            MethodInfo setSharedFormula = typeof(Cell).GetMethod(
                "SetSharedFormula",
                new[] { typeof(string), typeof(int) });

            if (setSharedFormula != null)
            {
                // Method exists – invoke it.
                setSharedFormula.Invoke(firstCell, new object[] { formula, 0 });
            }
            else
            {
                // Fallback: set the formula normally.
                firstCell.Formula = formula;
            }

            // 4. Apply the same (relative) formula to the remaining cells in C4:C12.
            for (int row = 4; row <= 12; row++)
            {
                Cell cell = worksheet.Cells[row, 2]; // Column C (zero‑based index 2)

                if (setSharedFormula != null)
                {
                    // Reference the shared formula (index 0). Passing null as the formula
                    // tells Aspose.Cells to use the shared formula defined earlier.
                    setSharedFormula.Invoke(cell, new object[] { null, 0 });
                }
                else
                {
                    // Fallback: set a row‑specific formula.
                    cell.Formula = $"=A{row}+B{row}";
                }
            }

            // 5. Calculate all formulas so that the workbook contains evaluated values.
            workbook.CalculateFormula();

            // 6. Save the workbook to disk.
            string outputPath = "SharedFormulaDemo.xlsx";

            // Ensure the directory exists (prevents FileNotFoundException on save).
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}