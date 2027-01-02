using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Path to the source Excel file
        const string inputPath = "input.xlsx";
        // Path for the resulting JSON file
        const string outputPath = "output.json";

        // Verify that the input file exists before attempting to load it
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0]; // work with the first worksheet

            // ------------------------------------------------------------
            // 1. Locate the "Status" column (case‑insensitive) in the header row (row 0)
            // ------------------------------------------------------------
            int statusColumnIndex = -1;
            Row headerRow = sheet.Cells.Rows[0];
            for (int col = 0; col <= headerRow.LastCell.Column; col++)
            {
                string header = sheet.Cells[0, col].StringValue?.Trim();
                if (!string.IsNullOrEmpty(header) &&
                    header.Equals("Status", StringComparison.OrdinalIgnoreCase))
                {
                    statusColumnIndex = col;
                    break;
                }
            }

            if (statusColumnIndex == -1)
            {
                Console.WriteLine("Error: Could not find a column named \"Status\" in the first row.");
                return;
            }

            // ------------------------------------------------------------
            // 2. Delete rows where the Status column value equals "Inactive"
            //    Iterate from bottom to top to keep row indexes stable.
            // ------------------------------------------------------------
            int lastDataRow = sheet.Cells.MaxDataRow;
            for (int row = lastDataRow; row >= 1; row--) // start after header (row 0)
            {
                string cellValue = sheet.Cells[row, statusColumnIndex].StringValue?.Trim();
                if (!string.IsNullOrEmpty(cellValue) &&
                    cellValue.Equals("Inactive", StringComparison.OrdinalIgnoreCase))
                {
                    sheet.Cells.DeleteRow(row);
                }
            }

            // ------------------------------------------------------------
            // 3. Export the filtered worksheet to JSON
            // ------------------------------------------------------------
            JsonSaveOptions jsonOptions = new JsonSaveOptions
            {
                ToExcelStruct = true,
                AlwaysExportAsJsonObject = true
            };

            // Save using the overload that accepts SaveOptions
            workbook.Save(outputPath, jsonOptions);
            Console.WriteLine($"Successfully exported filtered data to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
        }
    }
}