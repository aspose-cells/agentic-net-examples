// Title: Create row‑specific multiplication formulas in column B while iterating column A using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# loop through column A and set formula =Arow*row in column B | how to use a dynamic row number inside an Excel formula with Aspose.Cells .NET | calculate workbook after adding multiplication formulas using Aspose.Cells | save generated workbook with formulas to .xlsx in C# Aspose.Cells | generate a row‑based multiplication table programmatically with Aspose.Cells
// Tags: dynamic row reference formula Aspose.Cells | loop cells assign multiplication .NET | calculate all formulas workbook Aspose.Cells | export workbook to xlsx Aspose.Cells | populate column A with sequential values Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, fills column A with numbers 1‑10, iterates each row to place a formula in column B that multiplies the value in column A by the current row number (e.g., =A1*1), recalculates all formulas, prints the results, and saves the file as MultiplicationFormulaDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate column A with sample numeric data (1 to 10)
            const int startRow = 0; // zero‑based index for row 1
            const int endRow = 9;   // row 10 (zero‑based)
            for (int i = startRow; i <= endRow; i++)
            {
                cells[i, 0].PutValue(i + 1); // A1 = 1, A2 = 2, ...
            }

            // Loop through column A and assign incremental row references in a multiplication formula
            // Formula in column B: =A{row}*{row}
            for (int i = startRow; i <= endRow; i++)
            {
                int excelRowNumber = i + 1; // Excel rows are 1‑based
                string formula = $"=A{excelRowNumber}*{excelRowNumber}";
                cells[i, 1].Formula = formula; // B column
            }

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Output the results
            Console.WriteLine("Row\tA\tB (A*Row)");
            for (int i = startRow; i <= endRow; i++)
            {
                int excelRowNumber = i + 1;
                double aValue = cells[i, 0].DoubleValue;
                double bValue = cells[i, 1].DoubleValue;
                Console.WriteLine($"{excelRowNumber}\t{aValue}\t{bValue}");
            }

            // Save the workbook to verify the result (optional)
            string outputPath = "MultiplicationFormulaDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
