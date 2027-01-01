using System;
using Aspose.Cells;

namespace AsposeCellsWatchWindowDemo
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
                sheet.Name = "WatchDemo";

                // Populate some sample data and formulas
                // A column will hold base numbers, B-D will have formulas based on A
                for (int row = 1; row <= 10; row++) // rows 2..11 (0‑based index)
                {
                    // Base value in column A
                    sheet.Cells[row, 0].PutValue(row * 10); // A2 = 10, A3 = 20, ...

                    // Formula in column B: =A(row+1)*2
                    sheet.Cells[row, 1].Formula = $"=A{row + 1}*2";

                    // Formula in column C: =A(row+1)+5
                    sheet.Cells[row, 2].Formula = $"=A{row + 1}+5";

                    // Formula in column D: =B{row+1}+C{row+1}
                    sheet.Cells[row, 3].Formula = $"=B{row + 1}+C{row + 1}";
                }

                // Calculate all formulas so that watch window can show results
                workbook.CalculateFormula();

                // Define the range of cells we want to watch (B2:D11)
                string startColumn = "B";
                string endColumn = "D";
                int startRow = 2; // Excel row numbers (1‑based)
                int endRow = 11;

                Console.WriteLine("Adding cells to the Watch Window...");

                // Loop through each cell in the defined range and add it to the watch window
                for (int r = startRow; r <= endRow; r++)
                {
                    for (char c = startColumn[0]; c <= endColumn[0]; c++)
                    {
                        string cellName = $"{c}{r}";
                        int watchIndex = sheet.CellWatches.Add(cellName);
                        CellWatch watch = sheet.CellWatches[watchIndex];

                        Console.WriteLine($"Watch Added - Index: {watchIndex}, Cell: {watch.CellName}, Row: {watch.Row}, Column: {watch.Column}");
                    }
                }

                // Display the current values of the watched cells
                Console.WriteLine("\nCurrent values of watched cells:");
                foreach (CellWatch watch in sheet.CellWatches)
                {
                    Cell cell = sheet.Cells[watch.Row, watch.Column];
                    Console.WriteLine($"{watch.CellName}: Value = {cell.StringValue}, Formula = {cell.Formula}");
                }

                // Save the workbook to verify that watches are persisted (they are not saved in the file,
                // but the workbook will contain the data and formulas)
                string outputPath = "WatchWindowDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}