using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace PictureAnchorExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the image that will be inserted.
            // Replace with a valid image file path on your machine.
            string imagePath = "sample_picture.png";

            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at '{Path.GetFullPath(imagePath)}'.");
                return;
            }

            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Define a merged cell range that the picture will be anchored to.
            //    Example: merge cells B2:D3 (zero‑based indices: row 1‑2, column 1‑3).
            // ------------------------------------------------------------
            int firstRow = 1;      // B2 row index (zero‑based)
            int firstColumn = 1;   // B2 column index (zero‑based)
            int totalRows = 2;     // B2:D3 spans 2 rows
            int totalColumns = 3;  // B2:D3 spans 3 columns

            // Perform the merge.
            sheet.Cells.Merge(firstRow, firstColumn, totalRows, totalColumns);

            // ------------------------------------------------------------
            // 2. Add the picture. The Add method places the picture with its
            //    upper‑left corner at the specified cell. We'll later adjust
            //    the lower‑right corner to match the merged range.
            // ------------------------------------------------------------
            int pictureIndex = sheet.Pictures.Add(firstRow, firstColumn, imagePath);
            Picture picture = sheet.Pictures[pictureIndex];

            // ------------------------------------------------------------
            // 3. Anchor the picture to the merged range.
            //    - UpperLeftRow / UpperLeftColumn already point to the first cell.
            //    - Set LowerRightRow / LowerRightColumn to the last cell of the merge.
            //    - Use PlacementType.MoveAndSize so the picture moves and resizes
            //      together with the merged cells.
            // ------------------------------------------------------------
            picture.UpperLeftRow = firstRow;
            picture.UpperLeftColumn = firstColumn;
            picture.LowerRightRow = firstRow + totalRows - 1;      // last row of the merged area
            picture.LowerRightColumn = firstColumn + totalColumns - 1; // last column of the merged area

            // Ensure the picture is attached to cells (not placed inside a single cell).
            picture.IsPlacedInCell = false;

            // Set placement so it moves and sizes with the cells.
            picture.Placement = PlacementType.MoveAndSize;

            // Optional: adjust border or other visual properties.
            picture.BorderLineColor = System.Drawing.Color.Blue;
            picture.BorderWeight = 2;

            // ------------------------------------------------------------
            // 4. Save the workbook.
            // ------------------------------------------------------------
            string outputPath = "PictureAnchoredToMergedCells.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
                Console.WriteLine("The picture is anchored to the merged range B2:D3 and will move/size with it.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}