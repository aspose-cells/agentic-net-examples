using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Input and output file paths
        string inputPath = "input.xlsx";
        string outputPath = "output_pagebreakpreview.xlsx";

        Workbook workbook;

        // Load an existing workbook if it exists; otherwise create a new one with sample data
        if (System.IO.File.Exists(inputPath))
        {
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }
        }
        else
        {
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Sheet1";

            // Populate the sheet with enough rows to demonstrate page breaks
            for (int row = 0; row < 120; row++)
            {
                ws.Cells[row, 0].PutValue($"Row {row + 1}");
                ws.Cells[row, 1].PutValue(row * 10);
            }

            Console.WriteLine("Created a new workbook with sample data.");
        }

        // Enable Page Break Preview for the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];
        worksheet.IsPageBreakPreview = true;

        // Optional: set a comfortable zoom level for viewing
        worksheet.Zoom = 100;

        // Save the workbook
        try
        {
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved with Page Break Preview enabled to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}