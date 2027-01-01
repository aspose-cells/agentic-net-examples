// Title: Insert a picture anchored to cell H12, move its UpperLeftCell to I13, and verify the new position using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# insert image anchored to specific cell H12 | change picture UpperLeftCell to another cell programmatically Aspose.Cells | verify picture anchor cells after moving image in Aspose.Cells .NET | move picture from H12 to I13 while preserving size using Aspose.Cells | retrieve picture UpperLeftRow and UpperLeftColumn values Aspose.Cells C#
// Tags: insert picture anchored to cell Aspose.Cells | modify picture UpperLeftCell Aspose.Cells | adjust picture anchors after reposition Aspose.Cells | verify picture cell addresses C# | save workbook with positioned image Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsDemo
{
    // The example creates a new workbook, loads an image (or a fallback PNG) into a memory stream, inserts the picture linked to cell H12, then programmatically changes its UpperLeftRow and UpperLeftColumn to I13 while recalculating the lower‑right anchors to keep the original size, prints the verified cell addresses, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "PicturePositionDemo.xlsx";
            const string externalImagePath = "sample.jpg";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            MemoryStream imageStream = null;

            try
            {
                // ------------------------------------------------------------
                // 1. Prepare an image stream (fallback to a tiny PNG if file missing)
                // ------------------------------------------------------------
                imageStream = new MemoryStream();

                if (File.Exists(externalImagePath))
                {
                    // Load external image file into the stream
                    byte[] data = File.ReadAllBytes(externalImagePath);
                    imageStream.Write(data, 0, data.Length);
                }
                else
                {
                    // 1x1 transparent PNG (base64 encoded) as a fallback image
                    const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK2cAAAAASUVORK5CYII=";
                    byte[] pngBytes = Convert.FromBase64String(base64Png);
                    imageStream.Write(pngBytes, 0, pngBytes.Length);
                }

                imageStream.Position = 0;

                // ------------------------------------------------------------
                // 2. Insert picture linked to cell H12 (row 11, column 7)
                // ------------------------------------------------------------
                const int startRow = 11; // H12 -> row index 11
                const int startCol = 7;  // H12 -> column index 7

                Picture picture = worksheet.Shapes.AddPicture(
                    topRow: startRow,
                    leftColumn: startCol,
                    bottomRow: startRow,
                    rightColumn: startCol,
                    stream: imageStream);

                Console.WriteLine("Picture inserted and linked to cell H12.");

                // ------------------------------------------------------------
                // 3. Change UpperLeftCell to I13 (row 12, column 8)
                // ------------------------------------------------------------
                const int newRow = 12; // I13 -> row index 12
                const int newCol = 8;  // I13 -> column index 8

                picture.UpperLeftRow = newRow;
                picture.UpperLeftColumn = newCol;

                // Adjust lower‑right anchors to keep original size
                int rowOffset = picture.LowerRightRow - picture.UpperLeftRow;
                int colOffset = picture.LowerRightColumn - picture.UpperLeftColumn;
                picture.LowerRightRow = newRow + rowOffset;
                picture.LowerRightColumn = newCol + colOffset;

                Console.WriteLine("Picture UpperLeftCell moved to I13.");

                // ------------------------------------------------------------
                // 4. Verify the new position
                // ------------------------------------------------------------
                string upperLeftAddress = CellsHelper.CellIndexToName(picture.UpperLeftRow, picture.UpperLeftColumn);
                string lowerRightAddress = CellsHelper.CellIndexToName(picture.LowerRightRow, picture.LowerRightColumn);

                Console.WriteLine($"Verified UpperLeftCell: {upperLeftAddress}");
                Console.WriteLine($"Verified LowerRightCell: {lowerRightAddress}");

                // ------------------------------------------------------------
                // 5. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
            finally
            {
                // Ensure the memory stream is disposed
                imageStream?.Dispose();
            }
        }
    }
}
