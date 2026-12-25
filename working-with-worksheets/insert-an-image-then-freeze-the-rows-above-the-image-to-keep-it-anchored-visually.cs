using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        // Path to the image that will be inserted.
        // If the file does not exist, a simple placeholder PNG will be created.
        string imagePath = "sample_image.png";

        // Ensure the image file exists.
        if (!File.Exists(imagePath))
        {
            try
            {
                // A tiny 20x20 red square PNG (base64 encoded).
                const string base64Png =
                    "iVBORw0KGgoAAAANSUhEUgAAABQAAAAUCAYAAACNiR0NAAAAGXRFWHRTb2Z0d2FyZQB3d3cuaW5rc2NhcGUub3Jnm+48GgAAABh0RVh0U29mdHdhcmUAcGFpbnQubmV0IDQuMi4xMZ5VfQAAABl0RVh0Q3JlYXRpb24gVGltZQAwOS8wOS8xM+6Z/AAAABZ0RVh0U291cmNlAGh0dHA6Ly9leGFtcGxlLmNvbS9pbWFnZS5wbmcAAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(base64Png);
                File.WriteAllBytes(imagePath, pngBytes);
                Console.WriteLine($"Placeholder image created at '{Path.GetFullPath(imagePath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create placeholder image: {ex.Message}");
                return;
            }
        }

        // Create a new workbook and obtain the first worksheet.
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];

        try
        {
            // Insert the picture. Upper‑left corner at row index 2 (third row) and column index 1 (column B).
            int pictureIndex = worksheet.Pictures.Add(2, 1, imagePath);
            Picture picture = worksheet.Pictures[pictureIndex];

            // Set the placement so the picture moves and resizes with the cells.
            picture.Placement = PlacementType.MoveAndSize;

            // Freeze all rows above the picture's upper‑left row.
            // Use the 4‑parameter overload to avoid version‑specific issues.
            worksheet.FreezePanes(picture.UpperLeftRow, 0, picture.UpperLeftRow, 0);

            // Save the workbook.
            string outputPath = "ImageWithFrozenRows.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }
}