using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default format is XLSX)
            Workbook workbook = new Workbook();

            // Access the first worksheet and give it a friendly name
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "PageBreakPreviewDemo";

            // Populate the sheet with enough rows to generate visible page breaks
            // (Assuming default print settings, roughly 50 rows per printed page)
            for (int row = 0; row < 120; row++)
            {
                worksheet.Cells[row, 0].PutValue($"Row {row + 1}");
                worksheet.Cells[row, 1].PutValue(row * 10);
            }

            // Enable Page Break Preview mode for this worksheet
            worksheet.IsPageBreakPreview = true;

            // Set a comfortable zoom level so the preview is readable
            worksheet.Zoom = 100;

            // Save the workbook to disk
            string outputFile = "PageBreakPreviewDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            Console.WriteLine("Page Break Preview mode is enabled for the first worksheet.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}