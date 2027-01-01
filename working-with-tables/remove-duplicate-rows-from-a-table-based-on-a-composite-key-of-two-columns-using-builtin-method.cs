using System;
using Aspose.Cells;

namespace RemoveDuplicateRowsExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Populate sample data with duplicate rows based on a composite key (ID + Category)
                // Header row
                cells["A1"].PutValue("ID");
                cells["B1"].PutValue("Category");
                cells["C1"].PutValue("Value");

                // Data rows (some duplicates)
                // Row 2
                cells["A2"].PutValue(1);
                cells["B2"].PutValue("A");
                cells["C2"].PutValue(100);
                // Row 3 (duplicate of Row 2 on ID+Category)
                cells["A3"].PutValue(1);
                cells["B3"].PutValue("A");
                cells["C3"].PutValue(150);
                // Row 4
                cells["A4"].PutValue(2);
                cells["B4"].PutValue("B");
                cells["C4"].PutValue(200);
                // Row 5 (duplicate of Row 4 on ID+Category)
                cells["A5"].PutValue(2);
                cells["B5"].PutValue("B");
                cells["C5"].PutValue(250);
                // Row 6 (unique)
                cells["A6"].PutValue(3);
                cells["B6"].PutValue("C");
                cells["C6"].PutValue(300);

                Console.WriteLine("Before removing duplicates:");
                PrintRange(cells, 0, 0, 5, 2); // rows 0‑5 (including header), columns 0‑2

                // Define the range that contains the data (including header)
                int startRow = 0;          // zero‑based index, header row
                int startColumn = 0;       // column A
                int totalRows = 6;         // total rows including header (A1:C6)
                int totalColumns = 3;      // columns A, B, C

                // Composite key columns (zero‑based). Here we use ID (A) and Category (B)
                int[] keyColumns = new int[] { 0, 1 };

                // Remove duplicates based on the composite key.
                // Note: In some Aspose.Cells versions the parameter order is
                // (startRow, startColumn, totalRows, totalColumns, hasHeaders, keyColumns)
                cells.RemoveDuplicates(startRow, startColumn, totalRows, totalColumns, true, keyColumns);

                Console.WriteLine("\nAfter removing duplicates:");
                // After removal, the number of rows may have changed.
                // Re‑calculate the used range to print the result.
                int usedRows = worksheet.Cells.MaxDataRow + 1; // MaxDataRow is zero‑based
                PrintRange(cells, 0, 0, usedRows - 1, 2);

                // Save the workbook to verify the result in Excel
                string outputPath = "RemovedDuplicates.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Helper method to print a rectangular range to the console.
        /// </summary>
        static void PrintRange(Cells cells, int startRow, int startColumn, int endRow, int endColumn)
        {
            for (int r = startRow; r <= endRow; r++)
            {
                for (int c = startColumn; c <= endColumn; c++)
                {
                    Cell cell = cells[r, c];
                    string value = cell.Type == CellValueType.IsNull ? "" : cell.StringValue;
                    Console.Write(value);
                    if (c < endColumn) Console.Write("\t");
                }
                Console.WriteLine();
            }
        }
    }
}