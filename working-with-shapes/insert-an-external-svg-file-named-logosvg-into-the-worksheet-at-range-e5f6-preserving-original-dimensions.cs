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
            // Determine the directory of the executable – this is where we expect logo.svg to be located.
            string exeDir = Path.GetDirectoryName(System.Reflection.Assembly.GetExecutingAssembly().Location);
            if (exeDir == null)
            {
                Console.WriteLine("Unable to determine executable directory.");
                return;
            }

            // Full path to the external SVG file.
            string svgPath = Path.Combine(exeDir, "logo.svg");

            // Verify that the SVG file exists.
            if (!File.Exists(svgPath))
            {
                Console.WriteLine($"SVG file not found at path: {svgPath}");
                return;
            }

            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Target range is E5:F6.
            // Row and column indices are zero‑based, so E5 corresponds to row 4, column 4.
            int targetRow = 4;    // Row 5 in Excel (zero‑based)
            int targetColumn = 4; // Column E in Excel (zero‑based)

            // Add the SVG picture to the worksheet at the top‑left corner of the target cell.
            // Pictures.Add returns the index of the newly added picture.
            int pictureIndex = worksheet.Pictures.Add(targetRow, targetColumn, svgPath);
            Picture picture = worksheet.Pictures[pictureIndex];

            // Ensure the picture keeps its original dimensions.
            // By default Aspose.Cells inserts the picture with its native size.
            // Setting Placement to FreeFloating prevents Excel from automatically resizing it.
            picture.Placement = PlacementType.FreeFloating;

            // Reset any offset within the cell so the picture aligns exactly with the cell's top‑left corner.
            picture.UpperDeltaX = 0;
            picture.UpperDeltaY = 0;

            // Optionally, you can verify the original dimensions (in pixels) if needed:
            Console.WriteLine($"Inserted SVG with original size: {picture.OriginalWidth}x{picture.OriginalHeight} pixels.");

            // Save the workbook.
            string outputPath = Path.Combine(exeDir, "output.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"SVG inserted successfully. Workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}