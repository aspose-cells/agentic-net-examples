// Title: Recalculate all formulas in an Aspose.Cells workbook after deleting a specific row and column (C#)
// Common Searches: Aspose.Cells C# recalculate workbook formulas after deleting a row | How to update SUM formula after column removal using Aspose.Cells .NET | Calculate all formulas in Excel file after row and column deletions with Aspose.Cells | C# delete second row then second column and recalculate formulas Aspose.Cells | Workbook.CalculateFormula after modifying worksheet structure in Aspose.Cells
// Tags: Workbook.CalculateFormula after row and column deletion | adjust formulas after row and column removal Aspose.Cells | C# recalculate Excel formulas with Aspose.Cells | update SUM range after column removal Aspose.Cells | Aspose.Cells worksheet structure modification example

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFormulaRecalculation
{
    // The example creates a workbook, fills columns A and B with sample data, sets C1 to =SUM(A1:A5), deletes the second row and then the second column, calls Workbook.CalculateFormula to recompute all formulas, displays the updated formula and its value, and saves the workbook as RecalculatedWorkbook.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();                     // public Workbook()
                Worksheet worksheet = workbook.Worksheets[0];           // WorksheetCollection indexer

                // -----------------------------------------------------------------
                // 2. Populate sample data and a formula.
                //    A1:A5 = 1,2,3,4,5
                //    B1:B5 = 10,20,30,40,50
                //    C1   = =SUM(A1:A5)   (will automatically adjust after deletions)
                // -----------------------------------------------------------------
                for (int i = 0; i < 5; i++)
                {
                    worksheet.Cells[i, 0].PutValue(i + 1);               // Column A (index 0)
                    worksheet.Cells[i, 1].PutValue((i + 1) * 10);        // Column B (index 1)
                }

                // Set a formula in C1 that sums the range A1:A5
                worksheet.Cells["C1"].Formula = "=SUM(A1:A5)";

                Console.WriteLine("Initial workbook created.");
                Console.WriteLine($"C1 formula before deletions: {worksheet.Cells["C1"].Formula}");
                Console.WriteLine($"C1 value before calculation: {worksheet.Cells["C1"].StringValue}");

                // -----------------------------------------------------------------
                // 3. First deletion operation: delete the second row (row index 1, zero‑based).
                // -----------------------------------------------------------------
                worksheet.Cells.DeleteRow(1); // public void DeleteRow(int rowIndex)

                Console.WriteLine("Deleted row 2 (zero‑based index 1).");

                // -----------------------------------------------------------------
                // 4. Second deletion operation: delete the second column (column index 1, zero‑based).
                // -----------------------------------------------------------------
                worksheet.Cells.DeleteColumn(1); // public void DeleteColumn(int columnIndex)

                Console.WriteLine("Deleted column B (zero‑based index 1).");

                // -----------------------------------------------------------------
                // 5. Recalculate all formulas after the second deletion.
                //    Workbook.CalculateFormula() recalculates every formula in the workbook.
                // -----------------------------------------------------------------
                workbook.CalculateFormula(); // public void CalculateFormula()

                // -----------------------------------------------------------------
                // 6. Output the result of the formula after recalculation.
                // -----------------------------------------------------------------
                Cell resultCell = worksheet.Cells["C1"]; // Cells indexer returns Cell
                Console.WriteLine($"C1 formula after deletions: {resultCell.Formula}");
                Console.WriteLine($"C1 calculated value after deletions: {resultCell.StringValue}");

                // -----------------------------------------------------------------
                // 7. Save the workbook to verify the changes.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "RecalculatedWorkbook.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx); // public void Save(string fileName, SaveFormat saveFormat)

                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
