using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WatermarkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "WatermarkDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add sample data
                worksheet.Cells["A1"].PutValue("Product");
                worksheet.Cells["B1"].PutValue("Price");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(1.20);
                worksheet.Cells["A3"].PutValue("Banana");
                worksheet.Cells["B3"].PutValue(0.80);
                worksheet.Cells["A4"].PutValue("Total");
                worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas
                workbook.CalculateFormula();

                // Insert WordArt that will serve as a watermark
                Shape watermark = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1, // preset style
                    "CONFIDENTIAL",                   // text
                    0, 0,                             // top row & vertical offset (pixels)
                    0, 0,                             // left column & horizontal offset (pixels)
                    400, 200);                        // height & width (pixels)

                // Customize appearance
                watermark.Font.Color = System.Drawing.Color.LightGray;
                watermark.Font.Size = 48;
                // Bold and italic are set via TextEffect for WordArt
                watermark.TextEffect.FontBold = true;
                watermark.TextEffect.FontItalic = true;
                watermark.RotationAngle = -45;               // diagonal watermark
                watermark.Fill.Transparency = 0.8;           // semi‑transparent

                // Send shape to back by setting its Z‑order position to the lowest value
                watermark.ZOrderPosition = 0;

                // Lock the shape to prevent accidental changes
                watermark.IsLocked = true;

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}