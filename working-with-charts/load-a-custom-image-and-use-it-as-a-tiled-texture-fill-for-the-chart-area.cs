using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartTextureFillDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the custom image that will be used as a tiled texture.
            // You can pass the image path as the first command‑line argument,
            // otherwise the program will look for "texture.png" in the executable folder.
            string imagePath = args.Length > 0 ? args[0] : "texture.png";

            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file not found at \"{Path.GetFullPath(imagePath)}\".");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(30);

                // ------------------------------------------------------------
                // 2. Add a chart to the worksheet.
                // ------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Bind the data range to the chart.
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // ------------------------------------------------------------
                // 3. Load the image and apply it as a tiled texture fill
                //    for the chart area.
                // ------------------------------------------------------------
                byte[] imageBytes = File.ReadAllBytes(imagePath);

                // Set the fill type of the chart area to Texture.
                chart.ChartArea.Area.FillFormat.FillType = FillType.Texture;

                // Access the TextureFill object.
                TextureFill textureFill = chart.ChartArea.Area.FillFormat.TextureFill;

                // Assign the image data.
                textureFill.ImageData = imageBytes;

                // Enable tiling so the picture repeats across the whole area.
                textureFill.IsTiling = true;

                // Optional: adjust scaling (0.0 – 1.0). 0.5 means the picture will be
                // displayed at half its original size before tiling.
                textureFill.Scale = 0.5;

                // ------------------------------------------------------------
                // 4. Save the workbook.
                // ------------------------------------------------------------
                string outputPath = "ChartWithTiledTexture.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to \"{Path.GetFullPath(outputPath)}\".");
                Console.WriteLine("The chart area uses the specified image as a tiled texture fill.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart with tiled texture fill:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}