using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Paths for input and output files
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        Workbook workbook;

        // Load existing workbook if it exists; otherwise create a sample workbook
        if (File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading workbook \"{inputPath}\": {ex.Message}");
                return;
            }
        }
        else
        {
            // Create a new workbook with sample data
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Data";

            // Header
            ws.Cells["A1"].PutValue("Status");
            ws.Cells["B1"].PutValue("Value");

            // Sample rows
            ws.Cells["A2"].PutValue("Show");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["A3"].PutValue("Hide");
            ws.Cells["B3"].PutValue(20);
            ws.Cells["A4"].PutValue("Show");
            ws.Cells["B4"].PutValue(30);
            ws.Cells["A5"].PutValue("Hide");
            ws.Cells["B5"].PutValue(40);

            Console.WriteLine("Input file not found. Created a sample workbook with test data.");
        }

        // Work on the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Determine the last row that contains data (zero‑based index)
        int lastDataRow = worksheet.Cells.MaxDataRow;

        // Predicate: hide rows where column A contains the text "Hide" (case‑insensitive)
        for (int rowIndex = 0; rowIndex <= lastDataRow; rowIndex++)
        {
            Cell statusCell = worksheet.Cells[rowIndex, 0]; // Column A (index 0)

            if (statusCell.Value != null &&
                statusCell.StringValue.Equals("Hide", StringComparison.OrdinalIgnoreCase))
            {
                // Hide the entire row
                worksheet.Cells.HideRow(rowIndex);
                Console.WriteLine($"Row {rowIndex + 1} hidden (Status = \"{statusCell.StringValue}\").");
            }
        }

        // Save the modified workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving workbook: {ex.Message}");
        }
    }
}