// Title: Insert an image watermark at the lower‑right corner of an Excel worksheet while preserving its original dimensions using Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells add picture watermark to the last used cell in Excel | preserve original image size when inserting a watermark with Aspose.Cells workbook | set picture placement to MoveAndSize and make it semi‑transparent in Aspose.Cells | anchor an image to the bottom‑right corner of an Excel sheet using Aspose.Cells | apply semi‑transparent image watermark to an Excel worksheet programmatically
// Tags: add image watermark Aspose.Cells | picture placement MoveAndSize Excel | preserve original picture dimensions Aspose.Cells | anchor picture to last used cell Excel | set picture transparency FillFormat Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an Excel workbook, inserts a picture as a watermark on the first worksheet, disables auto‑sizing, sets the picture's width and height to its original image dimensions, anchors it to the last used row and column (lower‑right corner), aligns its top‑left corner to that cell, applies the MoveAndSize placement mode, optionally adjusts transparency via Fill.Transparency, and saves the workbook with the watermark applied.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_path> <watermark_image_path> [output_excel_path]");
            return;
        }

        string inputExcelPath = args[0];
        string watermarkImagePath = args[1];
        string outputExcelPath = args.Length >= 3 ? args[2] : "WatermarkedOutput.xlsx";

        // Verify files exist
        if (!File.Exists(inputExcelPath))
        {
            Console.WriteLine($"Error: Excel file not found at '{inputExcelPath}'.");
            return;
        }

        if (!File.Exists(watermarkImagePath))
        {
            Console.WriteLine($"Error: Image file not found at '{watermarkImagePath}'.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputExcelPath);
            Worksheet worksheet = workbook.Worksheets[0]; // Apply watermark to the first sheet

            // Add the picture (watermark) to the worksheet.
            // The Add method returns the index of the picture in the worksheet's Pictures collection.
            int pictureIndex = worksheet.Pictures.Add(0, 0, watermarkImagePath);
            Picture watermark = worksheet.Pictures[pictureIndex];

            // Preserve original size
            watermark.IsAutoSize = false; // Prevent automatic resizing
            // Width and Height properties are inherited from Shape.
            // Use the original dimensions of the image.
            watermark.Width = watermark.OriginalWidth;
            watermark.Height = watermark.OriginalHeight;

            // Determine the lower‑right corner of the used range.
            int lastRow = worksheet.Cells.MaxDataRow;
            int lastColumn = worksheet.Cells.MaxDataColumn;

            // Anchor the picture to the lower‑right cell.
            // UpperLeftRow/Column specify the cell that the top‑left corner of the picture aligns with.
            watermark.UpperLeftRow = lastRow;
            watermark.UpperLeftColumn = lastColumn;

            // Ensure the picture does not shift relative to the anchor cell.
            watermark.Top = 0;
            watermark.Left = 0;

            // Set placement so the picture moves and sizes with the cells if they change.
            watermark.Placement = PlacementType.MoveAndSize;

            // Optional: make the picture semi‑transparent to behave like a watermark.
            // This uses the FillFormat's Transparency property (value 0‑255, where 255 is fully transparent).
            // If the FillFormat is not available, this step can be omitted.
            try
            {
                watermark.Fill.Transparency = 150; // Approx. 60% transparent
            }
            catch
            {
                // FillFormat may not support Transparency for all image types; ignore if not supported.
            }

            // Save the workbook with the watermark.
            workbook.Save(outputExcelPath);
            Console.WriteLine($"Watermark added successfully. Output saved to '{outputExcelPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
        }
    }
}
