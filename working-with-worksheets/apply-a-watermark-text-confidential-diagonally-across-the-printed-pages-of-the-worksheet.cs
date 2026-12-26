using System;
using System.Drawing;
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
                // -----------------------------------------------------------------
                // 1. Create a new workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // creates a blank workbook
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Add some sample data so the file is not empty
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // -----------------------------------------------------------------
                // 2. Add a WordArt shape that will act as the watermark
                // -----------------------------------------------------------------
                // Parameters: effect, text, font name, size, bold, italic,
                // topRow, top, leftColumn, left, height, width
                Shape watermark = sheet.Shapes.AddTextEffect(
                    MsoPresetTextEffect.TextEffect1,          // preset effect
                    "CONFIDENTIAL",                           // watermark text
                    "Arial Black",                            // font name
                    80,                                       // font size (points)
                    false,                                    // bold
                    false,                                    // italic
                    0, 0,                                     // top row & offset
                    0, 0,                                     // left column & offset
                    500,                                      // height (pixels)
                    1200);                                    // width (pixels)

                // -----------------------------------------------------------------
                // 3. Configure the appearance of the watermark
                // -----------------------------------------------------------------
                // Rotate the shape so it appears diagonally
                watermark.RotationAngle = -45; // degrees

                // Make the shape semi‑transparent
                watermark.Fill.FillType = FillType.Solid;
                watermark.Fill.SolidFill.Color = Color.LightGray;
                watermark.Fill.Transparency = 0.7; // 70% transparent

                // Remove the outline by setting line weight to zero
                watermark.Line.Weight = 0;

                // Set the font colour (overrides the solid fill colour for WordArt)
                watermark.Font.Color = Color.DarkGray;
                watermark.Font.Size = 80;
                watermark.Font.IsBold = true;

                // Ensure the shape is placed behind the cells when printed
                watermark.Placement = PlacementType.FreeFloating;
                watermark.IsLocked = false; // allow printing without locking

                // -----------------------------------------------------------------
                // 4. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "WatermarkedWorkbook.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}