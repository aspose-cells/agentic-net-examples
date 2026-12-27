using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartPictureBackgroundDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the picture that will be used as background.
            const string picturePath = "background.png";

            // Verify that the picture file exists before proceeding.
            if (!File.Exists(picturePath))
            {
                Console.WriteLine($"Error: Picture file \"{picturePath}\" not found.");
                return;
            }

            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart.
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart to the worksheet.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart.
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Apply picture background fill to the chart area.
                // 1. Set the fill type to Texture (used for picture fills).
                chart.ChartArea.Area.FillFormat.FillType = FillType.Texture;

                // 2. Load the image bytes.
                byte[] pictureBytes = File.ReadAllBytes(picturePath);

                // 3. Assign the image data to the texture fill.
                chart.ChartArea.Area.FillFormat.TextureFill.ImageData = pictureBytes;

                // Save the workbook with the chart.
                const string outputPath = "ChartWithPictureBackground.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart with picture background:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}