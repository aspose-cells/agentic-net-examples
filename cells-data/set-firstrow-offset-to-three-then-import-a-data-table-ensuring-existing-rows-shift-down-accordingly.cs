using Aspose.Cells;
using System;
using System.Data;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Insert three rows at the top so existing rows shift down
            sheet.Cells.InsertRows(0, 3);

            // Build a sample DataTable to import
            DataTable dt = new DataTable();
            dt.Columns.Add("Name");
            dt.Columns.Add("Age", typeof(int));
            dt.Rows.Add("Alice", 30);
            dt.Rows.Add("Bob", 25);
            dt.Rows.Add("Charlie", 35);

            // Import the DataTable manually starting at row index 3 (fourth row), column 0
            int startRow = 3;
            int startColumn = 0;

            // Write column headers
            for (int c = 0; c < dt.Columns.Count; c++)
            {
                sheet.Cells[startRow, startColumn + c].PutValue(dt.Columns[c].ColumnName);
            }

            // Write data rows
            for (int r = 0; r < dt.Rows.Count; r++)
            {
                for (int c = 0; c < dt.Columns.Count; c++)
                {
                    sheet.Cells[startRow + 1 + r, startColumn + c].PutValue(dt.Rows[r][c]);
                }
            }

            // Save the workbook
            string outputPath = "Output.xlsx";

            // Ensure the directory for the output file exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}