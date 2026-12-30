using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeResizeDemo
{
    class Program
    {
        /// <summary>
        /// Resizes a shape (picture) proportionally so that it fits inside a target cell range
        /// while preserving its original aspect ratio.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare input files
                // -----------------------------------------------------------------
                string workbookPath = "Input.xlsx";
                string picturePath = "sample_picture.png";

                // Verify that the picture file exists
                if (!File.Exists(picturePath))
                {
                    Console.WriteLine($"Error: Picture file \"{picturePath}\" not found.");
                    return;
                }

                // -----------------------------------------------------------------
                // 2. Load or create workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook \"{workbookPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook.");
                }

                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 3. Define the target cell range (e.g., B2:E10)
                // -----------------------------------------------------------------
                string targetRangeAddress = "B2:E10";
                Aspose.Cells.Range targetRange = sheet.Cells.CreateRange(targetRangeAddress);
                int startRow = targetRange.FirstRow;
                int startColumn = targetRange.FirstColumn;
                int endRow = targetRange.RowCount + startRow - 1;
                int endColumn = targetRange.ColumnCount + startColumn - 1;

                // -----------------------------------------------------------------
                // 4. Calculate the pixel dimensions of the target range
                // -----------------------------------------------------------------
                int targetHeightPixels = 0;
                for (int r = startRow; r <= endRow; r++)
                {
                    targetHeightPixels += sheet.Cells.GetRowHeightPixel(r);
                }

                int targetWidthPixels = 0;
                for (int c = startColumn; c <= endColumn; c++)
                {
                    targetWidthPixels += sheet.Cells.GetColumnWidthPixel(c);
                }

                Console.WriteLine($"Target range \"{targetRangeAddress}\" size: {targetWidthPixels} px (W) x {targetHeightPixels} px (H)");

                // -----------------------------------------------------------------
                // 5. Insert the picture (if not already present)
                // -----------------------------------------------------------------
                int pictureIndex = sheet.Pictures.Add(startRow, startColumn, picturePath);
                Picture picture = sheet.Pictures[pictureIndex];

                // -----------------------------------------------------------------
                // 6. Retrieve original dimensions of the picture
                // -----------------------------------------------------------------
                int originalWidth = picture.OriginalWidth;   // in pixels
                int originalHeight = picture.OriginalHeight; // in pixels

                Console.WriteLine($"Original picture size: {originalWidth} px (W) x {originalHeight} px (H)");

                // -----------------------------------------------------------------
                // 7. Compute scaling factor while preserving aspect ratio
                // -----------------------------------------------------------------
                double widthScale = (double)targetWidthPixels / originalWidth;
                double heightScale = (double)targetHeightPixels / originalHeight;
                double scale = Math.Min(widthScale, heightScale); // fit inside both dimensions

                // Uncomment the next line if up‑scaling is acceptable.
                // scale = Math.Min(scale, 1.0);

                int newWidth = (int)Math.Round(originalWidth * scale);
                int newHeight = (int)Math.Round(originalHeight * scale);

                Console.WriteLine($"Scaling factor: {scale:F4}");
                Console.WriteLine($"Resized picture size: {newWidth} px (W) x {newHeight} px (H)");

                // -----------------------------------------------------------------
                // 8. Apply new size to the picture (using Width/Height in points)
                // -----------------------------------------------------------------
                // Convert pixels to points (1 point = 1/72 inch, 1 pixel ≈ 0.75 point at 96 DPI)
                const double pixelToPoint = 0.75;
                picture.Width = (int)Math.Round(newWidth * pixelToPoint);
                picture.Height = (int)Math.Round(newHeight * pixelToPoint);

                // -----------------------------------------------------------------
                // 9. Position the picture inside the target range
                // -----------------------------------------------------------------
                picture.UpperLeftRow = startRow;
                picture.UpperLeftColumn = startColumn;
                picture.Top = 0;
                picture.Left = 0;

                int remainingWidth = targetWidthPixels - newWidth;
                int remainingHeight = targetHeightPixels - newHeight;

                if (remainingWidth > 0)
                {
                    picture.Left = remainingWidth / 2;
                }

                if (remainingHeight > 0)
                {
                    picture.Top = remainingHeight / 2;
                }

                // -----------------------------------------------------------------
                // 10. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "ShapeResized.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}