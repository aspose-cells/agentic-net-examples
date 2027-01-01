using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace InsertSvgIntoMergedCells
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the SVG file that will be inserted.
            // Replace this with the actual path to your SVG icon.
            string svgPath = "icon.svg";

            if (!File.Exists(svgPath))
            {
                Console.WriteLine($"Error: SVG file not found at '{Path.GetFullPath(svgPath)}'.");
                return;
            }

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Merge the range C3:D4 (zero‑based indices: row 2‑3, column 2‑3).
                sheet.Cells.Merge(2, 2, 2, 2);

                // Load the SVG file into a memory stream and add it as a picture.
                using (FileStream svgStream = new FileStream(svgPath, FileMode.Open, FileAccess.Read))
                {
                    int pictureIndex = sheet.Pictures.Add(2, 2, svgStream);
                    Picture picture = sheet.Pictures[pictureIndex];

                    // Ensure the picture moves and resizes together with the cells.
                    picture.Placement = PlacementType.MoveAndSize;

                    // Explicitly set the picture bounds to the merged range.
                    picture.UpperLeftRow = 2;      // Row C3 (zero‑based)
                    picture.UpperLeftColumn = 2;   // Column C
                    picture.LowerRightRow = 3;     // Row D4 (zero‑based)
                    picture.LowerRightColumn = 3;  // Column D

                    // Keep the aspect ratio while scaling.
                    picture.IsAspectRatioLocked = true;
                }

                // Save the workbook.
                string outputPath = "Workbook_With_SVG.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}