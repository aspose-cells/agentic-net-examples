// Title: Assign a relative formula to each cell in column B using a loop with Aspose.Cells for .NET (C#)
// Common Searches: C# loop to set a row‑specific formula in column B with Aspose.Cells | how to apply =Arow*2 formula to B1:B5 programmatically using Aspose.Cells | verify calculated values after assigning formulas in Aspose.Cells .NET | Aspose.Cells calculate formulas after setting them in a loop | save workbook after applying formulas to column B using Aspose.Cells C#
// Tags: assign column B formula loop Aspose.Cells C# | relative reference formula A row Aspose.Cells | calculate workbook formulas Aspose.Cells | output cell value and formula Aspose.Cells | save workbook as XLSX Aspose.Cells | populate column A numeric data Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, fills A1:A5 with numbers 1‑5, then iterates rows 0‑4 to assign the formula "=A{row+1}*2" to cells B1:B5 so each B cell references its own row in column A. After calling CalculateFormula, it prints each B cell's computed value and stored formula, and finally saves the workbook as ColumnBFormulaDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate column A with sample numeric data (A1:A5)
            for (int row = 0; row < 5; row++)
            {
                cells[row, 0].PutValue(row + 1); // A1=1, A2=2, ..., A5=5
            }

            // Assign the same relative formula to each cell in column B (B1:B5)
            // Formula: =A{row}*2  (e.g., B2 = A2*2)
            for (int row = 0; row < 5; row++)
            {
                // Cells are zero‑based: column 1 = B, row index = row
                string formula = $"=A{row + 1}*2";
                cells[row, 1].Formula = formula;
                Console.WriteLine($"Set B{row + 1} formula to \"{formula}\"");
            }

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Verify the results by printing the values and the stored formulas
            Console.WriteLine("\nVerification of column B values and formulas:");
            for (int row = 0; row < 5; row++)
            {
                Cell bCell = cells[row, 1];
                Console.WriteLine(
                    $"B{row + 1}: Value = {bCell.Value}, Formula = {bCell.Formula}");
            }

            // Save the workbook to disk (optional, demonstrates persistence)
            string outputPath = "ColumnBFormulaDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
