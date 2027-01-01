// Title: Copy a worksheet row and keep relative formula references intact using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy row and update relative formulas automatically | preserve relative cell references when duplicating rows with Aspose.Cells | how to use Cells.CopyRow to maintain formula references in .xlsx files | adjust formulas after copying rows in Aspose.Cells for .NET | copy row with formulas adjusted to new row index using Aspose.Cells C#
// Tags: cells.CopyRow preserve relative formulas | adjust formula references after row duplication Aspose.Cells | copy row with formula update .xlsx C# | Aspose.Cells row copy maintaining calculations | relative formula handling in Aspose.Cells row copy

using System;
using System.IO;
using Aspose.Cells;

namespace PreserveFormulaReferencesDemo
{
    // The example creates a workbook, sets values and relative formulas in the first two rows, calculates them, then uses Cells.CopyRow(cells, 0, 2) to copy the first row to the third row. The formula in B3 is automatically adjusted to reference A3, the workbook is recalculated, results are displayed, and the file is saved as an .xlsx workbook.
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

                // Populate sample data in the first row (row index 0)
                cells["A1"].PutValue(10);               // A1 = 10
                cells["B1"].Formula = "=A1*2";          // B1 = A1 * 2 (relative reference)

                // Populate second row to show that copying does not affect it
                cells["A2"].PutValue(20);
                cells["B2"].Formula = "=A2*2";

                // Calculate formulas before copying
                workbook.CalculateFormula();

                Console.WriteLine("Before copying rows:");
                PrintRow(cells, 0);
                PrintRow(cells, 1);

                // Copy the first row (row index 0) to the third row (row index 2)
                // Use the overload that specifies the source Cells collection.
                cells.CopyRow(cells, 0, 2);

                // Recalculate formulas after the copy operation
                workbook.CalculateFormula();

                Console.WriteLine("\nAfter copying row 1 to row 3:");
                PrintRow(cells, 2);

                // Verify that the formula in B3 has been updated to reference A3
                string copiedFormula = cells["B3"].Formula;
                Console.WriteLine($"\nFormula in B3 after copy: {copiedFormula}");
                Console.WriteLine($"Calculated value in B3: {cells["B3"].Value}");

                // Save the workbook
                string outputPath = "PreserveFormulaReferencesDemo.xlsx";
                try
                {
                    workbook.Save(outputPath);
                    Console.WriteLine($"\nWorkbook saved to: {outputPath}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine("Error saving workbook:");
                    Console.WriteLine(saveEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        static void PrintRow(Cells cells, int rowIndex)
        {
            // Convert zero‑based index to Excel style row number for display
            int displayRow = rowIndex + 1;
            string aCell = cells[$"A{displayRow}"].Value?.ToString() ?? "null";
            string bCellValue = cells[$"B{displayRow}"].Value?.ToString() ?? "null";
            string bCellFormula = cells[$"B{displayRow}"].Formula ?? "none";

            Console.WriteLine($"Row {displayRow}: A = {aCell}, B = {bCellValue} (Formula: {bCellFormula})");
        }
    }
}
