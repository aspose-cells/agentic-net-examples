using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AddPictureToCell
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the image file that will be inserted.
            string imagePath = "sample.jpg";

            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file \"{imagePath}\" not found.");
                return;
            }

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the target cell (K5). Row and column indices are zero‑based.
                int targetRow = 4;      // Row 5 -> index 4
                int targetColumn = 10;  // Column K -> index 10

                // Add the picture to the worksheet at the specified cell.
                int pictureIndex = worksheet.Pictures.Add(targetRow, targetColumn, imagePath);
                Picture picture = worksheet.Pictures[pictureIndex];

                // Place the picture inside the cell rather than floating over cells.
                picture.IsPlacedInCell = true;

                // Retrieve the cell's dimensions in pixels.
                int columnWidthInPixels = worksheet.Cells.GetColumnWidthPixel(targetColumn);
                int rowHeightInPixels = worksheet.Cells.GetRowHeightPixel(targetRow);

                // Resize the picture to fit exactly within the cell boundaries.
                picture.Width = columnWidthInPixels;
                picture.Height = rowHeightInPixels;

                // Optional: remove any border that might be added by default.
                picture.BorderWeight = 0;
                picture.BorderLineColor = Color.Transparent;

                // Save the workbook.
                string outputPath = "output.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Picture successfully added to cell K5 and saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}