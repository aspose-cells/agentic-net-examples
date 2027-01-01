using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertAndScalePicture
{
    class Program
    {
        /// <summary>
        /// Inserts a picture into a worksheet and scales it proportionally so that it fits entirely
        /// within a specified cell range.
        /// </summary>
        /// <param name="args">
        /// args[0] - Full path to the source image file (required).
        /// args[1] - Full path for the output Excel file (required).
        /// args[2] - Target cell range in A1 style (optional, default "C3:E6").
        /// </param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length < 2)
            {
                Console.WriteLine("Usage: InsertAndScalePicture <imagePath> <outputPath> [targetRange]");
                Console.WriteLine(@"Example: InsertAndScalePicture ""C:\Images\logo.png"" ""C:\Result\output.xlsx"" ""C3:E6""");
                return;
            }

            string imagePath = args[0];
            string outputPath = args[1];
            string targetRange = args.Length >= 3 ? args[2] : "C3:E6";

            // Verify image file exists
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{imagePath}'.");
                return;
            }

            // Ensure output directory exists
            try
            {
                string outDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory: {ex.Message}");
                return;
            }

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Parse the target range (e.g., "C3:E6")
                Aspose.Cells.Range range;
                try
                {
                    range = worksheet.Cells.CreateRange(targetRange);
                }
                catch (Exception)
                {
                    Console.WriteLine($"Error: Invalid target range '{targetRange}'.");
                    return;
                }

                int startRow = range.FirstRow;
                int startColumn = range.FirstColumn;
                int endRow = startRow + range.RowCount - 1;
                int endColumn = startColumn + range.ColumnCount - 1;

                // Calculate total pixel width of the target range
                double totalWidthPixels = 0;
                for (int col = startColumn; col <= endColumn; col++)
                {
                    totalWidthPixels += worksheet.Cells.GetColumnWidthPixel(col);
                }

                // Calculate total pixel height of the target range
                double totalHeightPixels = 0;
                for (int row = startRow; row <= endRow; row++)
                {
                    totalHeightPixels += worksheet.Cells.GetRowHeightPixel(row);
                }

                // Insert the picture at the top‑left cell of the range
                int pictureIndex;
                try
                {
                    pictureIndex = worksheet.Pictures.Add(startRow, startColumn, imagePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error inserting picture: {ex.Message}");
                    return;
                }

                Picture picture = worksheet.Pictures[pictureIndex];
                picture.Placement = PlacementType.MoveAndSize; // Move and resize with cells

                // Original dimensions (in pixels)
                int originalWidth = picture.OriginalWidth;
                int originalHeight = picture.OriginalHeight;

                if (originalWidth == 0 || originalHeight == 0)
                {
                    Console.WriteLine("Error: Unable to retrieve original picture dimensions.");
                    return;
                }

                // Compute scaling factor to fit within the target range while preserving aspect ratio
                double widthScale = totalWidthPixels / originalWidth;
                double heightScale = totalHeightPixels / originalHeight;
                double scale = Math.Min(widthScale, heightScale);

                // Apply scaled dimensions
                picture.Width = (int)Math.Round(originalWidth * scale);
                picture.Height = (int)Math.Round(originalHeight * scale);

                // Center the picture within the range (offsets are relative to the start cell)
                double excessWidth = totalWidthPixels - picture.Width;
                double excessHeight = totalHeightPixels - picture.Height;
                picture.Left = (int)Math.Round(excessWidth / 2);
                picture.Top = (int)Math.Round(excessHeight / 2);

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Picture inserted and scaled successfully. Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}