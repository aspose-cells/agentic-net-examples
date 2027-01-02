using System;
using Aspose.Cells;

namespace AsposeCellsSortDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Header
                worksheet.Cells["A1"].PutValue("Name");
                worksheet.Cells["B1"].PutValue("Age");
                worksheet.Cells["C1"].PutValue("Score");

                // Sample rows (unsorted)
                worksheet.Cells["A2"].PutValue("John");
                worksheet.Cells["B2"].PutValue(25);
                worksheet.Cells["C2"].PutValue(85);

                worksheet.Cells["A3"].PutValue("Alice");
                worksheet.Cells["B3"].PutValue(30);
                worksheet.Cells["C3"].PutValue(92);

                worksheet.Cells["A4"].PutValue("Bob");
                worksheet.Cells["B4"].PutValue(22);
                worksheet.Cells["C4"].PutValue(78);

                worksheet.Cells["A5"].PutValue("Eve");
                worksheet.Cells["B5"].PutValue(28);
                worksheet.Cells["C5"].PutValue(88);

                Console.WriteLine("=== Data BEFORE sorting ===");
                PrintRange(worksheet, 0, 4, 0, 2);

                // -----------------------------------------------------------------
                // 2. Configure the DataSorter to sort by column A (index 0) ascending.
                // -----------------------------------------------------------------
                // DataSorter is accessed via the Workbook object.
                DataSorter sorter = workbook.DataSorter;

                // Set the first sort key to column A (0) and order to Ascending.
                sorter.Key1 = 0;                     // Column A
                sorter.Order1 = SortOrder.Ascending; // Ascending order

                // Define the area to be sorted (including header row if you want it sorted as well).
                // Here we sort rows 1‑5 (indexes 0‑4) and columns A‑C (indexes 0‑2).
                CellArea sortArea = new CellArea
                {
                    StartRow = 0,    // Row 1 (header)
                    EndRow = 4,      // Row 5
                    StartColumn = 0, // Column A
                    EndColumn = 2    // Column C
                };

                // Perform the sort.
                sorter.Sort(worksheet.Cells, sortArea);

                // -----------------------------------------------------------------
                // 3. Output the sorted data and optionally save the workbook.
                // -----------------------------------------------------------------
                Console.WriteLine("\n=== Data AFTER sorting by Column A (Ascending) ===");
                PrintRange(worksheet, 0, 4, 0, 2);

                // Save the result so you can verify it in Excel.
                string outputPath = "SortedByColumnA.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to \"{outputPath}\"");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Helper method to print a rectangular range of cells to the console.
        /// </summary>
        /// <param name="ws">Worksheet containing the data.</param>
        /// <param name="startRow">Zero‑based start row index.</param>
        /// <param name="endRow">Zero‑based end row index (inclusive).</param>
        /// <param name="startCol">Zero‑based start column index.</param>
        /// <param name="endCol">Zero‑based end column index (inclusive).</param>
        private static void PrintRange(Worksheet ws, int startRow, int endRow, int startCol, int endCol)
        {
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    Cell cell = ws.Cells[row, col];
                    // Use StringValue for text and numeric cells to avoid formatting issues.
                    Console.Write(cell.StringValue);
                    if (col < endCol) Console.Write("\t");
                }
                Console.WriteLine();
            }
        }
    }
}