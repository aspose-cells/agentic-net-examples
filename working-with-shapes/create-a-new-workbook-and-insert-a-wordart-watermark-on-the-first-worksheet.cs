using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WatermarkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Add a WordArt shape that will serve as the watermark
                // Parameters: style, text, topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
                Shape watermark = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,   // preset style
                    "CONFIDENTIAL",                     // watermark text
                    0, 0,                               // top row and pixel offset
                    0, 0,                               // left column and pixel offset
                    200, 600);                          // height and width in pixels

                // Configure the appearance of the watermark
                // Make the text semi‑transparent
                watermark.Fill.Transparency = 0.8; // 0 = opaque, 1 = fully transparent

                // Rotate the watermark for a typical diagonal look
                watermark.RotationAngle = -45; // degrees

                // Send the shape behind the cells so it behaves like a true watermark
                watermark.ZOrderPosition = -1; // negative Z‑order places it behind cell content

                // Optional: reduce the size of the font if needed
                watermark.Font.Size = 48;
                watermark.Font.Color = System.Drawing.Color.Gray;

                // Save the workbook
                string outputPath = "WatermarkDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the watermark:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}