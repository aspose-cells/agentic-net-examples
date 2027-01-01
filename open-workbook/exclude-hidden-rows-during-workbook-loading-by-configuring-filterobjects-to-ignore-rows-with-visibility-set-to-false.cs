using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Paths for the source workbook (with hidden rows) and the result workbook
        string sourcePath = "InputWithHiddenRows.xlsx";
        string resultPath = "OutputWithoutHiddenRows.xlsx";

        // Ensure the source file exists – if not, create a demo workbook with hidden rows
        if (!File.Exists(sourcePath))
        {
            CreateDemoWorkbookWithHiddenRows(sourcePath);
            Console.WriteLine($"Demo workbook created at '{sourcePath}'.");
        }

        try
        {
            // ------------------------------------------------------------
            // 1. Load the workbook (no special LoadOptions needed)
            // ------------------------------------------------------------
            Workbook workbook = new Workbook(sourcePath);
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 2. Remove hidden rows after loading
            // ------------------------------------------------------------
            // Iterate from the bottom to avoid index shifting when removing rows
            for (int rowIndex = sheet.Cells.MaxDataRow; rowIndex >= 0; rowIndex--)
            {
                Row row = sheet.Cells.Rows[rowIndex];
                if (row.IsHidden)
                {
                    sheet.Cells.Rows.RemoveAt(rowIndex);
                }
            }

            // ------------------------------------------------------------
            // 3. Verify that hidden rows are not present
            // ------------------------------------------------------------
            int totalRows = sheet.Cells.MaxDataRow + 1; // zero‑based index + 1
            Console.WriteLine($"Rows after removing hidden rows: {totalRows}");

            Console.WriteLine("Visible row indices (zero‑based):");
            for (int i = 0; i <= sheet.Cells.MaxDataRow; i++)
            {
                Console.Write($"{i} ");
            }
            Console.WriteLine();

            // ------------------------------------------------------------
            // 4. Save the filtered workbook
            // ------------------------------------------------------------
            workbook.Save(resultPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved without hidden rows to '{resultPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }

    /// <summary>
    /// Creates a simple workbook with a few rows, some of which are hidden.
    /// This method is only used when the demo input file does not already exist.
    /// </summary>
    /// <param name="path">File path where the workbook will be saved.</param>
    private static void CreateDemoWorkbookWithHiddenRows(string path)
    {
        try
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate sample data
            ws.Cells["A1"].PutValue("ID");
            ws.Cells["B1"].PutValue("Name");
            ws.Cells["A2"].PutValue(1);
            ws.Cells["B2"].PutValue("Alice");
            ws.Cells["A3"].PutValue(2);
            ws.Cells["B3"].PutValue("Bob");
            ws.Cells["A4"].PutValue(3);
            ws.Cells["B4"].PutValue("Charlie");
            ws.Cells["A5"].PutValue(4);
            ws.Cells["B5"].PutValue("Diana");

            // Hide rows 2 and 4 (zero‑based indices 1 and 3)
            ws.Cells.Rows[1].IsHidden = true; // Row 2
            ws.Cells.Rows[3].IsHidden = true; // Row 4

            wb.Save(path, SaveFormat.Xlsx);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to create demo workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}