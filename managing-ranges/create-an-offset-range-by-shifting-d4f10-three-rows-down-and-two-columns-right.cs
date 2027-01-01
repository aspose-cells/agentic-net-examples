// Title: Shift an Excel range D4:F10 three rows down and two columns right using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# offset a range by rows and columns | How to move range D4:F10 to G7:I13 with GetOffset in Aspose.Cells | Copy original range to a new location using Aspose.Cells GetOffset method | Create offset range and copy values in Aspose.Cells .NET example | Set label at start of offset range in Excel using Aspose.Cells
// Tags: range offset operation Aspose.Cells | copy range values Aspose.Cells | CreateRange API Aspose.Cells | write label to cell Aspose.Cells | shift Excel cells programmatically Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a workbook, fills the D4:F10 range with its cell addresses, defines that range with CreateRange, offsets it three rows down and two columns right (resulting in G7:I13) using the offset operation, copies the original values to the new location, writes an "Offset Start" label at the beginning of the shifted range, and saves the file as an XLSX workbook.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the original range D4:F10 (zero‑based indices)
            int startRow = 3; // D4 row
            int startCol = 3; // D4 column
            int endRow = 9;   // D10 row
            int endCol = 5;   // F10 column

            // Fill the original range with its cell addresses
            for (int row = startRow; row <= endRow; row++)
            {
                for (int col = startCol; col <= endCol; col++)
                {
                    string address = CellsHelper.CellIndexToName(row, col);
                    worksheet.Cells[row, col].PutValue(address);
                }
            }

            // Create the original Range object
            Aspose.Cells.Range originalRange = worksheet.Cells.CreateRange(
                startRow,
                startCol,
                endRow - startRow + 1,
                endCol - startCol + 1);

            // Offset the range: 3 rows down, 2 columns right (G7:I13)
            Aspose.Cells.Range offsetRange = originalRange.GetOffset(3, 2);

            // Copy the values from the original range to the offset range
            offsetRange.Copy(originalRange);

            // Write a label at the start of the offset range
            worksheet.Cells[offsetRange.FirstRow, offsetRange.FirstColumn].PutValue("Offset Start");

            // Save the workbook
            string outputPath = "OffsetRangeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved to '{outputPath}'.");
            Console.WriteLine($"Original range: D4:F10 (rows {startRow}-{endRow}, cols {startCol}-{endCol})");
            Console.WriteLine($"Offset range:  G7:I13 (rows {offsetRange.FirstRow}-{offsetRange.FirstRow + offsetRange.RowCount - 1}, cols {offsetRange.FirstColumn}-{offsetRange.FirstColumn + offsetRange.ColumnCount - 1})");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
