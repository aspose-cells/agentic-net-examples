// Title: Copy a range to a new workbook and freeze the top row using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy range from one workbook to another | freeze first row after copying data with Aspose.Cells .NET | copy A1:C5 range to new workbook and keep header visible Aspose.Cells | using FreezePanes to lock top row in destination worksheet Aspose.Cells | example of range.Copy between workbooks in C# Aspose.Cells
// Tags: copy range between workbooks Aspose.Cells C# | freeze top row FreezePanes Aspose.Cells | copy A1:C5 to new workbook Aspose.Cells | preserve header visibility Aspose.Cells .NET | range.Copy method Aspose.Cells example

using System;
using Aspose.Cells;
using AsposeRange = Aspose.Cells.Range;

// The code creates a source workbook, fills cells A1:C5, defines that range, creates a destination workbook, copies the range to the same address, freezes the first row with FreezePanes, and saves the result as CopiedRangeWithFrozenTopRow.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a source workbook and populate it with sample data
            // ------------------------------------------------------------
            Workbook sourceWorkbook = new Workbook(); // default Xlsx format
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
            Cells srcCells = sourceSheet.Cells;

            // Fill a 5x3 block (A1:C5) with sample values
            for (int row = 0; row < 5; row++)
            {
                for (int col = 0; col < 3; col++)
                {
                    srcCells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Define the source range (A1:C5)
            AsposeRange sourceRange = srcCells.CreateRange("A1:C5");

            // ------------------------------------------------------------
            // 2. Create a new workbook that will receive the copied range
            // ------------------------------------------------------------
            Workbook destWorkbook = new Workbook(); // creates a workbook with one default sheet
            Worksheet destSheet = destWorkbook.Worksheets[0];
            Cells destCells = destSheet.Cells;

            // Define the destination range where the data will be copied.
            AsposeRange destRange = destCells.CreateRange("A1:C5");

            // ------------------------------------------------------------
            // 3. Copy the source range into the destination range
            // ------------------------------------------------------------
            sourceRange.Copy(destRange);

            // ------------------------------------------------------------
            // 4. Freeze the top row in the destination worksheet view
            // ------------------------------------------------------------
            // Freeze at cell A2 (row index 1, column index 0) with 1 frozen row and 0 frozen columns.
            destSheet.FreezePanes(1, 0, 1, 0);

            // ------------------------------------------------------------
            // 5. Save the destination workbook
            // ------------------------------------------------------------
            string outputPath = "CopiedRangeWithFrozenTopRow.xlsx";
            destWorkbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Range copied successfully and top row frozen. File saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
