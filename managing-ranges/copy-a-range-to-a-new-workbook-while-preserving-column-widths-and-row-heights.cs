// Title: Copy an Excel range to a new workbook while preserving column widths and row heights using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# copy range to another workbook keep column widths | How to preserve row heights when copying a range with Aspose.Cells .NET | Copy A1:D10 from one workbook to a new file with original dimensions in C# | Transfer Excel range with formatting and size using Aspose.Cells API | Programmatically duplicate a worksheet range preserving column width Aspose.Cells
// Tags: copy range with original column widths Aspose.Cells | retain row heights when copying Excel range .NET | Aspose.Cells create new workbook from range | transfer Excel range dimensions C# | programmatic column width copy Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads a source workbook (creating a sample if missing), defines the A1:D10 range, copies its data, formulas, and formatting to a matching range in a new workbook, then iterates over the range's columns and rows to transfer the original column widths and row heights before saving the destination file.
class Program
{
    static void Main()
    {
        // Paths for source and destination workbooks
        const string sourcePath = "source.xlsx";
        const string destinationPath = "destination.xlsx";

        try
        {
            // Load the source workbook; create a sample if it does not exist
            Workbook sourceWorkbook;
            if (File.Exists(sourcePath))
            {
                sourceWorkbook = new Workbook(sourcePath);
            }
            else
            {
                sourceWorkbook = CreateSampleWorkbook();
                sourceWorkbook.Save(sourcePath);
                Console.WriteLine($"Sample source workbook created at '{sourcePath}'.");
            }

            // Define the range to copy (A1:D10)
            Worksheet srcSheet = sourceWorkbook.Worksheets[0];
            const string srcRangeAddress = "A1:D10";
            Aspose.Cells.Range srcRange = srcSheet.Cells.CreateRange(srcRangeAddress);

            // Prepare the destination workbook
            Workbook destWorkbook = new Workbook();
            Worksheet destSheet = destWorkbook.Worksheets[0];
            Aspose.Cells.Range destRange = destSheet.Cells.CreateRange(srcRangeAddress);

            // 1. Copy data, formulas, formatting, etc.
            srcRange.Copy(destRange);

            // 2. Preserve column widths
            int firstCol = srcRange.FirstColumn;
            int colCount = srcRange.ColumnCount;
            for (int i = 0; i < colCount; i++)
            {
                int colIndex = firstCol + i;
                double width = srcSheet.Cells.GetColumnWidth(colIndex);
                destSheet.Cells.SetColumnWidth(colIndex, width);
            }

            // 3. Preserve row heights
            int firstRow = srcRange.FirstRow;
            int rowCount = srcRange.RowCount;
            for (int i = 0; i < rowCount; i++)
            {
                int rowIndex = firstRow + i;
                double height = srcSheet.Cells.GetRowHeight(rowIndex);
                destSheet.Cells.SetRowHeight(rowIndex, height);
            }

            // Save the destination workbook
            destWorkbook.Save(destinationPath);
            Console.WriteLine($"Range '{srcRangeAddress}' copied to new workbook with column widths and row heights preserved.");
            Console.WriteLine($"Destination file saved as '{destinationPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Creates a sample workbook with data, column widths, and row heights
    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];

        // Populate sample data (10 rows x 4 columns)
        for (int row = 0; row < 10; row++)
        {
            for (int col = 0; col < 4; col++)
            {
                ws.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
            }
        }

        // Set varying column widths
        ws.Cells.SetColumnWidth(0, 12); // Column A
        ws.Cells.SetColumnWidth(1, 20); // Column B
        ws.Cells.SetColumnWidth(2, 15); // Column C
        ws.Cells.SetColumnWidth(3, 25); // Column D

        // Set varying row heights
        for (int row = 0; row < 10; row++)
        {
            ws.Cells.SetRowHeight(row, 12 + row); // Incremental height for demonstration
        }

        return wb;
    }
}
