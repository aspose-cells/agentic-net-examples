using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WatermarkFreezeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to save the resulting workbook
                string outputPath = "WatermarkFreeze.xlsx";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // ------------------------------------------------------------
                // 1. Add a watermark (WordArt) to the top of the worksheet
                // ------------------------------------------------------------
                // Parameters: style, text, topRow, top (pixel offset), leftColumn, left (pixel offset), height (pixel), width (pixel)
                Shape watermark = worksheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "CONFIDENTIAL",
                    topRow: 0,
                    top: 0,
                    leftColumn: 0,
                    left: 0,
                    height: 100,
                    width: 400);

                // Configure the appearance of the watermark
                watermark.RotationAngle = -45;                     // Diagonal orientation
                watermark.Fill.Transparency = 0.5;                // 50% transparent
                watermark.Placement = PlacementType.FreeFloating; // Does not move with cells

                // Note: Fill.ForeColor and Line.ForeColor are not available in the current API version,
                // so they are omitted. The watermark will use default colors.

                // ------------------------------------------------------------
                // 2. Freeze the rows that contain the watermark
                // ------------------------------------------------------------
                // Freeze the first 5 rows (rows 0‑4). The split occurs just below row 5 (index 5).
                worksheet.FreezePanes(row: 5, column: 0, freezedRows: 5, freezedColumns: 0);

                // ------------------------------------------------------------
                // 3. Add some sample data below the frozen area (optional)
                // ------------------------------------------------------------
                for (int i = 6; i <= 15; i++)
                {
                    worksheet.Cells[i, 0].PutValue($"Item {i - 5}");
                    worksheet.Cells[i, 1].PutValue(i * 10);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Watermark added and top rows frozen.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}