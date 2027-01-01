// Title: Insert a conditional SUMIF formula into each row with a flag column using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells add IF‑wrapped SUMIF formula per row based on a flag column | How to generate dynamic SUMIF formulas in Excel with Aspose.Cells C# macro style | Aspose.Cells example for inserting conditional SUMIF only when flag equals 1 | Programmatically set Excel formulas with IF and SUMIF using Aspose.Cells in C# | Create a workbook with a conditional SUMIF column using Aspose.Cells C#
// Tags: aspocells insert conditional sumif formula csharp | excel formula generation aspocells | csharp macro style formula insertion aspocells | conditional sumif based on flag column aspocells | calculate workbook formulas aspocells

using System;
using Aspose.Cells;

namespace ConditionalSumIfDemo
{
    // The C# program creates a new workbook, populates Item, Amount, and Flag columns, then loops through each data row to place an IF‑wrapped SUMIF formula in column D that sums amounts for matching items only when the Flag cell equals 1, calculates all formulas, and saves the file as ConditionalSumIf.xlsx.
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

                // Define headers
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Amount");
                cells["C1"].PutValue("Flag");
                cells["D1"].PutValue("Conditional SumIf");

                // Sample data (you can replace this with reading from an external file if needed)
                string[] items = { "Apple", "Banana", "Apple", "Orange", "Banana", "Apple" };
                double[] amounts = { 10, 20, 15, 5, 25, 30 };
                int[] flags = { 1, 0, 1, 1, 0, 1 }; // 1 = apply formula, 0 = leave blank

                int startDataRow = 2; // Excel rows are 1‑based; row 2 is the first data row
                for (int i = 0; i < items.Length; i++)
                {
                    int rowIndex = startDataRow + i - 1; // zero‑based index for Cells collection
                    cells[rowIndex, 0].PutValue(items[i]);      // Column A
                    cells[rowIndex, 1].PutValue(amounts[i]);   // Column B
                    cells[rowIndex, 2].PutValue(flags[i]);     // Column C (Flag)
                }

                // Determine the last row that contains data
                int lastDataRow = startDataRow + items.Length - 1;

                // Insert conditional SUMIF formula into column D for each row
                for (int row = startDataRow; row <= lastDataRow; row++)
                {
                    // Zero‑based indices for Cells collection
                    int rowIdxZero = row - 1;

                    // Build the formula:
                    // =IF(C{row}=1, SUMIF(A$2:A${lastRow}, A{row}, B$2:B${lastRow}), "")
                    string formula = $"=IF(C{row}=1,SUMIF(A$2:A${lastDataRow},A{row},B$2:B${lastDataRow}),\"\")";

                    cells[rowIdxZero, 3].Formula = formula; // Column D
                }

                // Calculate all formulas
                workbook.CalculateFormula();

                // Save the workbook
                string outputPath = "ConditionalSumIf.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred: " + ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
