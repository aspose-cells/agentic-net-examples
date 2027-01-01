using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Tables;

class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file '{inputPath}' not found.");
            return;
        }

        // Load the workbook
        Workbook workbook;
        try
        {
            workbook = new Workbook(inputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load workbook '{inputPath}': {ex.Message}");
            return;
        }

        // Assume the first worksheet contains the table
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // Identify the table (ListObject). If there is no ListObject, treat the whole sheet as the table.
        ListObject table = null;
        if (worksheet.ListObjects.Count > 0)
        {
            table = worksheet.ListObjects[0];
        }

        // Determine the range that represents the data area
        int startRow, endRow, startColumn, endColumn;

        if (table != null)
        {
            // Table includes header row; data starts after header
            startRow = table.StartRow + 1;
            endRow = table.EndRow;
            startColumn = table.StartColumn;
            endColumn = table.EndColumn;
        }
        else
        {
            // No explicit table – use the used range of the worksheet
            // Cells.MaxDisplayRange returns an Aspose.Cells.Range in recent versions
            Aspose.Cells.Range usedRange = cells.MaxDisplayRange;
            startRow = usedRange.FirstRow;
            endRow = usedRange.FirstRow + usedRange.RowCount - 1;
            startColumn = usedRange.FirstColumn;
            endColumn = usedRange.FirstColumn + usedRange.ColumnCount - 1;
        }

        // Identify the required column by header name (e.g., "RequiredColumn")
        const string requiredColumnHeader = "RequiredColumn";
        int requiredColumnIndex = -1;

        // Scan the header row (assumed to be the first row of the range)
        for (int col = startColumn; col <= endColumn; col++)
        {
            int headerRow = startRow - 1;
            if (headerRow < 0) continue; // safety check

            Cell headerCell = cells[headerRow, col];
            if (headerCell != null &&
                headerCell.Type != CellValueType.IsNull &&
                string.Equals(headerCell.StringValue?.Trim(), requiredColumnHeader, StringComparison.OrdinalIgnoreCase))
            {
                requiredColumnIndex = col;
                break;
            }
        }

        if (requiredColumnIndex == -1)
        {
            Console.WriteLine($"Required column '{requiredColumnHeader}' not found in the header row.");
            return;
        }

        // Loop from bottom to top to safely delete rows without affecting the loop index
        for (int row = endRow; row >= startRow; row--)
        {
            try
            {
                Cell targetCell = cells[row, requiredColumnIndex];

                // Determine if the cell is "null" (blank or contains no value)
                bool isNull = targetCell == null ||
                              targetCell.Type == CellValueType.IsNull ||
                              string.IsNullOrWhiteSpace(targetCell.StringValue);

                if (isNull)
                {
                    // Delete the entire row (zero‑based index)
                    cells.DeleteRows(row, 1);
                    Console.WriteLine($"Deleted row {row + 1} because '{requiredColumnHeader}' is null.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing row {row + 1}: {ex.Message}");
            }
        }

        // Ensure the output directory exists
        try
        {
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
            return;
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}