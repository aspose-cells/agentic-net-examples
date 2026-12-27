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

            // Define the row offset (zero‑based). Row index 5 corresponds to the 6th row in Excel.
            int offsetRow = 5;

            // Prepare a sample DataTable to import
            DataTable table = new DataTable("Sample");
            table.Columns.Add("ID", typeof(int));
            table.Columns.Add("Name", typeof(string));
            table.Rows.Add(1, "Alice");
            table.Rows.Add(2, "Bob");
            table.Rows.Add(3, "Charlie");

            // Insert rows at the offset position to push existing rows down
            sheet.Cells.InsertRows(offsetRow, table.Rows.Count);

            // Manually import the DataTable values (Aspose.Cells version may not expose ImportDataTable)
            for (int i = 0; i < table.Rows.Count; i++)
            {
                DataRow dr = table.Rows[i];
                sheet.Cells[offsetRow + i, 0].PutValue(dr["ID"]);
                sheet.Cells[offsetRow + i, 1].PutValue(dr["Name"]);
            }

            // Define output file path
            string outputPath = "Output.xlsx";

            // Ensure the directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}