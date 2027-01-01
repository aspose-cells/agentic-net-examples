using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Paths – adjust as needed
            string inputWorkbookPath = "input.xlsx";
            string outputWorkbookPath = "output.xlsx";
            string pictureFilePath = "logo.png";

            // Load existing workbook or create a new one
            Workbook workbook;
            if (File.Exists(inputWorkbookPath))
            {
                workbook = new Workbook(inputWorkbookPath);
                Console.WriteLine($"Loaded workbook from '{inputWorkbookPath}'.");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook because the input file was not found.");
            }

            // Work with the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Sheet1";

            // -------------------------------------------------
            // 1. Add a picture (if the picture file exists)
            // -------------------------------------------------
            if (File.Exists(pictureFilePath))
            {
                // Add picture at cell B2 (row index 1, column index 1)
                int pictureRow = 1;
                int pictureColumn = 1;
                int pictureIndex = sheet.Pictures.Add(pictureRow, pictureColumn, pictureFilePath);
                Picture picture = sheet.Pictures[pictureIndex];

                // Optional: set explicit size (pixels)
                picture.Width = 200;
                picture.Height = 100;

                Console.WriteLine($"Inserted picture from '{pictureFilePath}'.");
            }
            else
            {
                Console.WriteLine($"Picture file '{pictureFilePath}' not found – skipping picture insertion.");
            }

            // -------------------------------------------------
            // 2. Add a semi‑transparent watermark overlay
            // -------------------------------------------------
            string watermarkText = "CONFIDENTIAL";

            // Add a text effect shape as watermark
            Shape watermark = sheet.Shapes.AddTextEffect(
                MsoPresetTextEffect.TextEffect1,
                watermarkText,
                "Arial",
                72,
                true,
                false,
                0,
                0,
                500,
                100,
                0,
                0);

            // Rotate the watermark for a typical diagonal appearance
            watermark.RotationAngle = -45;

            // Make the watermark semi‑transparent (80% transparent)
            watermark.Fill.Transparency = 0.8; // 0 = opaque, 1 = fully transparent

            // Optional visual tweaks – commented out because some APIs may not be available in all versions
            // watermark.Fill.ForeColor = Color.LightGray;   // Set fill color if supported
            // watermark.Line.IsVisible = false;            // Hide outline if supported

            // Note: Z‑ordering may not be required; the shape will appear above existing content.
            // If needed, you can adjust the order using the ZOrder method in supported versions.

            Console.WriteLine("Added semi‑transparent watermark.");

            // -------------------------------------------------
            // 3. Save the workbook
            // -------------------------------------------------
            workbook.Save(outputWorkbookPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputWorkbookPath}'.");
        }
        catch (Exception ex)
        {
            // Report any errors without swallowing them
            Console.Error.WriteLine("An error occurred:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}