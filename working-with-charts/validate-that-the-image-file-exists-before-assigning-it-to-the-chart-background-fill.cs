using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartBackgroundImageDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the image that will be used as chart background
            string imagePath = "chartBackground.png";

            // Verify that the image file exists before proceeding
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Error: Image file \"{imagePath}\" does not exist.");
                Console.WriteLine("The chart will be created without a background image.");
            }

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["B3"].PutValue(150);
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B4"].PutValue(180);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // If the image file exists, load it and assign it to the chart background
                if (File.Exists(imagePath))
                {
                    try
                    {
                        byte[] imageBytes = File.ReadAllBytes(imagePath);

                        // Set the fill type to texture (picture) and assign the image data
                        chart.ChartArea.Area.FillFormat.FillType = FillType.Texture;
                        chart.ChartArea.Area.FillFormat.ImageData = imageBytes;

                        Console.WriteLine("Chart background image applied successfully.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to apply chart background image: {ex.Message}");
                    }
                }
                else
                {
                    // Optionally set a solid fill to indicate no image was used
                    chart.ChartArea.Area.FillFormat.FillType = FillType.Solid;
                    chart.ChartArea.Area.FillFormat.SolidFill.Color = System.Drawing.Color.LightGray;
                }

                // Save the workbook
                string outputPath = "ChartWithBackground.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to \"{outputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}