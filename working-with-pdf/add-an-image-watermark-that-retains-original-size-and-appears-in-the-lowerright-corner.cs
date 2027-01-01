using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Path to the image that will be used as a watermark.
            // Replace with a valid path on your machine.
            string imagePath = "watermark.png";

            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{Path.GetFullPath(imagePath)}'");
                return;
            }

            // Create a new workbook (or load an existing one if you prefer)
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // OPTIONAL: Populate the sheet with some data so we have a visible area.
            // This is only for demonstration; remove if you are working with an existing file.
            sheet.Cells["A1"].PutValue("Sample Data");
            sheet.Cells["B2"].PutValue(123);
            sheet.Cells["C3"].PutValue(DateTime.Now);

            // Determine the lower‑right cell of the used range.
            // If the sheet is empty, MaxDataRow/Column return -1, so we default to row 0/col 0.
            int lastRow = sheet.Cells.MaxDataRow >= 0 ? sheet.Cells.MaxDataRow : 0;
            int lastCol = sheet.Cells.MaxDataColumn >= 0 ? sheet.Cells.MaxDataColumn : 0;

            // Add the picture anchored to the lower‑right cell.
            int picIndex = sheet.Pictures.Add(lastRow, lastCol, imagePath);
            Picture watermark = sheet.Pictures[picIndex];

            // Keep the original dimensions of the image.
            watermark.IsAutoSize = true;

            // Ensure the picture moves and resizes with the cells (optional, but typical for watermarks).
            watermark.Placement = PlacementType.MoveAndSize;

            // Get cell dimensions in pixels.
            double cellWidth = sheet.Cells.GetColumnWidthPixel(lastCol);
            double cellHeight = sheet.Cells.GetRowHeightPixel(lastRow);

            // Calculate offsets so the picture's lower‑right corner aligns with the cell's lower‑right corner.
            double offsetX = cellWidth - watermark.OriginalWidth;
            double offsetY = cellHeight - watermark.OriginalHeight;

            // Apply offsets. The Shape class uses integer pixel values.
            watermark.Left = (int)Math.Round(offsetX);
            watermark.Top = (int)Math.Round(offsetY);

            // Save the workbook.
            string outputPath = "Workbook_With_Watermark.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}