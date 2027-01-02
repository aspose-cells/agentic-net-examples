using System;
using System.Data;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string outputPath = "MergedCellImportDemo.xlsx";

        // 1. Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        // 2. Merge a range of cells (A1:B1) – this will be the target we want to skip
        worksheet.Cells.Merge(0, 0, 1, 2); // Row 0, Column 0, 1 row, 2 columns (A1:B1)

        // 3. Prepare a DataTable that contains data for the same area
        DataTable dt = new DataTable();
        dt.Columns.Add("Col1", typeof(string));
        dt.Columns.Add("Col2", typeof(string));

        dt.Rows.Add("FirstRow-Value1", "FirstRow-Value2");
        dt.Rows.Add("SecondRow-Value1", "SecondRow-Value2");
        dt.Rows.Add("ThirdRow-Value1", "ThirdRow-Value2");

        // 4. Manually import the DataTable while skipping merged cells
        try
        {
            int startRow = 1; // start after the merged header row
            int startCol = 0;

            for (int i = 0; i < dt.Rows.Count; i++)
            {
                for (int j = 0; j < dt.Columns.Count; j++)
                {
                    int targetRow = startRow + i;
                    int targetCol = startCol + j;

                    // Skip if the target cell is part of a merged range
                    if (worksheet.Cells[targetRow, targetCol].IsMerged)
                        continue;

                    worksheet.Cells[targetRow, targetCol].PutValue(dt.Rows[i][j]);
                }
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during import: {ex.Message}");
            return;
        }

        // 5. Save the workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
            return;
        }

        // 6. Verify the result by printing the values of the first few cells
        Console.WriteLine("\nCell values after import (merged cells should be unchanged):");
        Console.WriteLine($"A1 (merged start): \"{worksheet.Cells[0, 0].StringValue}\"");
        Console.WriteLine($"B1 (merged continuation): \"{worksheet.Cells[0, 1].StringValue}\"");
        Console.WriteLine($"A2: \"{worksheet.Cells[1, 0].StringValue}\"");
        Console.WriteLine($"B2: \"{worksheet.Cells[1, 1].StringValue}\"");
        Console.WriteLine($"A3: \"{worksheet.Cells[2, 0].StringValue}\"");
        Console.WriteLine($"B3: \"{worksheet.Cells[2, 1].StringValue}\"");
    }
}