using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the source Excel file (must exist). Adjust as needed.
        string sourcePath = Path.Combine(Environment.CurrentDirectory, "SourceData.xlsx");
        // Path where the result will be saved.
        string resultPath = Path.Combine(Environment.CurrentDirectory, "ResultWithSubtotal.xlsx");

        // Verify source file exists.
        if (!File.Exists(sourcePath))
        {
            Console.WriteLine($"Source file not found: {sourcePath}");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(sourcePath);
            Worksheet worksheet = workbook.Worksheets[0]; // Work with the first sheet.

            // Layout assumptions:
            // - Row 0 contains column headers.
            // - Data starts from row 1.
            // - Column B (index 1) is the grouping column.
            // - Column C (index 2) will be subtotaled using the MAX function.
            int headerRowIndex = 0;
            int groupByColumnIndex = 1; // Column B
            int subtotalColumnIndex = 2; // Column C
            int lastDataRowIndex = worksheet.Cells.MaxDataRow;

            int dataRowsCount = lastDataRowIndex - headerRowIndex; // Number of data rows after the header.
            if (dataRowsCount <= 0)
            {
                Console.WriteLine("No data rows found to apply subtotals.");
                return;
            }

            // Gather groups: each entry holds (groupValue, startRow, endRow)
            var groups = new List<(string groupValue, int startRow, int endRow)>();
            int startRow = headerRowIndex + 1;
            string currentGroup = worksheet.Cells[startRow, groupByColumnIndex].StringValue;
            int groupStart = startRow;

            for (int row = startRow; row <= lastDataRowIndex; row++)
            {
                string cellValue = worksheet.Cells[row, groupByColumnIndex].StringValue;
                if (cellValue != currentGroup)
                {
                    groups.Add((currentGroup, groupStart, row - 1));
                    currentGroup = cellValue;
                    groupStart = row;
                }
            }
            // Add the final group
            groups.Add((currentGroup, groupStart, lastDataRowIndex));

            // Insert subtotal rows after each group (process in reverse order to keep indices valid)
            for (int i = groups.Count - 1; i >= 0; i--)
            {
                var grp = groups[i];
                double max = double.MinValue;
                for (int r = grp.startRow; r <= grp.endRow; r++)
                {
                    double val = worksheet.Cells[r, subtotalColumnIndex].DoubleValue;
                    if (val > max) max = val;
                }

                // Insert a new row after the group's last row
                int insertRowIndex = grp.endRow + 1;
                worksheet.Cells.InsertRows(insertRowIndex, 1);

                // Write label and max value
                worksheet.Cells[insertRowIndex, groupByColumnIndex].PutValue("Max");
                worksheet.Cells[insertRowIndex, subtotalColumnIndex].PutValue(max);
            }

            // Save the modified workbook.
            workbook.Save(resultPath);
            Console.WriteLine($"Subtotal applied successfully. Result saved to: {resultPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}