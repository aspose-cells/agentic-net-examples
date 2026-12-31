using System;
using System.IO;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

namespace CopyRangeWithFormulasDemo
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

                // ------------------------------------------------------------
                // Build a source range (A1:C2) that contains formulas.
                // The formulas reference cells both inside and outside the range
                // to demonstrate that dependencies are preserved after copying.
                // ------------------------------------------------------------

                // Simple values
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["B1"].PutValue(20);
                sheet.Cells["C1"].PutValue(30);

                // Formulas that reference other cells
                sheet.Cells["D1"].Formula = "=A1+B1";          // D1 = A1 + B1
                sheet.Cells["E1"].Formula = "=SUM(A1:C1)";    // E1 = SUM(A1:C1)
                sheet.Cells["A2"].Formula = "=D1*2";          // A2 depends on a cell outside the source range
                sheet.Cells["B2"].Formula = "=A2+5";          // B2 depends on a formula inside the source range
                sheet.Cells["C2"].Formula = "=B2-A1";         // C2 has mixed dependencies

                // Define the source range that we want to copy (A1:C2)
                AsposeRange sourceRange = sheet.Cells.CreateRange("A1:C2");

                // Destination start cell (e.g., G5)
                int destRow = 4;    // zero‑based index, G5 => row 4 (5th row)
                int destColumn = 6; // column G => index 6

                // Create the destination range with the same size as the source
                AsposeRange destRange = sheet.Cells.CreateRange(
                    destRow,
                    destColumn,
                    sourceRange.RowCount,
                    sourceRange.ColumnCount);

                // Perform the copy (copies values, formulas, and styles)
                sourceRange.Copy(destRange);

                // Recalculate all formulas to ensure that the copied formulas evaluate correctly
                workbook.CalculateFormula();

                // Output some results to the console for verification
                Console.WriteLine("Source range (A1:C2) formulas and values:");
                PrintRange(sheet, sourceRange);

                Console.WriteLine("\nDestination range (G5:I6) after copy:");
                PrintRange(sheet, destRange);

                // Save the workbook (ensure the directory exists)
                string outputPath = "CopyRangeWithFormulas.xlsx";
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Helper method to print formulas (if any) and the displayed value of each cell in a range.
        /// </summary>
        private static void PrintRange(Worksheet sheet, AsposeRange range)
        {
            for (int i = 0; i < range.RowCount; i++)
            {
                for (int j = 0; j < range.ColumnCount; j++)
                {
                    Cell cell = sheet.Cells[range.FirstRow + i, range.FirstColumn + j];
                    string address = cell.Name;
                    string formula = string.IsNullOrEmpty(cell.Formula) ? "" : $"Formula={cell.Formula}";
                    string value = cell.StringValue;
                    Console.Write($"{address}: {value} {formula}".TrimEnd() + "\t");
                }
                Console.WriteLine();
            }
        }
    }
}