using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Paths for input and output workbooks.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook or create a sample one if it does not exist.
            if (File.Exists(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "Sheet1";

                // Sample data and formulas.
                ws.Cells["A1"].PutValue(10);
                ws.Cells["B1"].PutValue(20);
                ws.Cells["C1"].Formula = "=A1+B1";

                ws.Cells["A2"].PutValue(5);
                ws.Cells["B2"].PutValue(7);
                ws.Cells["C2"].Formula = "=A2+B2";

                // Save the sample workbook for future runs.
                workbook.Save(inputPath);
                Console.WriteLine($"Created sample workbook \"{inputPath}\" with formulas.");
            }

            // Work with the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the source range that contains formulas.
            Aspose.Cells.Range sourceRange = worksheet.Cells.CreateRange("A1:C2");

            // Destination start cell (E1). Row and column indices are zero‑based.
            int destFirstRow = 0;      // Row 1
            int destFirstColumn = 4;   // Column E (A=0, B=1, C=2, D=3, E=4)

            // Move the range; relative formula references are adjusted automatically.
            sourceRange.MoveTo(destFirstRow, destFirstColumn);
            Console.WriteLine($"Moved range \"{sourceRange.Address}\" to start at cell {CellsHelper.ColumnIndexToName(destFirstColumn)}{destFirstRow + 1}.");

            // Recalculate formulas after the move.
            workbook.CalculateFormula();

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output full exception details for debugging.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.ToString());
        }
    }
}