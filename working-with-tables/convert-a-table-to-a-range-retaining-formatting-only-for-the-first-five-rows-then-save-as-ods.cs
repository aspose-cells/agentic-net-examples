using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;
using AsposeRange = Aspose.Cells.Range;

class TableToRangeConverter
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.ods";

        try
        {
            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Load the existing workbook
            Workbook workbook = new Workbook(inputPath);

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Ensure the worksheet contains at least one table (ListObject)
            if (sheet.ListObjects.Count == 0)
            {
                Console.WriteLine("No tables found on the worksheet.");
                return;
            }

            // Get the first table
            ListObject table = sheet.ListObjects[0];

            // Capture the range coordinates before converting the table
            int startRow = table.StartRow;
            int startColumn = table.StartColumn;
            int rowCount = table.EndRow - table.StartRow + 1;      // Table height
            int columnCount = table.EndColumn - table.StartColumn + 1; // Table width

            // Convert the table to a normal range (the ListObject is removed)
            table.ConvertToRange();

            // Create a range object that corresponds to the former table area
            AsposeRange range = sheet.Cells.CreateRange(startRow, startColumn, rowCount, columnCount);

            // Keep formatting for the first five rows; clear formatting for the rest
            int totalRows = range.RowCount;
            int rowsToKeep = Math.Min(5, totalRows);
            int firstRowIndex = range.FirstRow;

            for (int i = rowsToKeep; i < totalRows; i++)
            {
                // Access the worksheet row that belongs to the range and reset its style
                Row row = sheet.Cells.Rows[firstRowIndex + i];
                row.SetStyle(workbook.DefaultStyle);
            }

            // Save the modified workbook as ODS format
            workbook.Save(outputPath, SaveFormat.Ods);

            Console.WriteLine($"Conversion completed and saved as {outputPath}.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}