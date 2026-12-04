// Title: Apply a wood grain texture fill to a chart area using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set chart area background to a custom texture image | programmatically add wood grain texture to an Excel chart with Aspose.Cells | load image bytes and use FillType.Texture for chart area in Aspose.Cells .NET | change chart area fill to a texture in C# Aspose.Cells example | how to use texture fill for chart background in an Aspose.Cells workbook
// Tags: chart area texture fill using image bytes | Aspose.Cells FillType.Texture for chart background | Excel chart custom texture fill C# | wood grain image as chart area background | apply texture fill to chart area Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds sample data, inserts a column chart, loads a 'woodgrain.png' image from the executable folder, sets the chart area's FillFormat to FillType.Texture with the image bytes, optionally adjusts the chart area size, and saves the result as 'ChartWithWoodTexture.xlsx'.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate some sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("Q1");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Q2");
            sheet.Cells["B3"].PutValue(150);
            sheet.Cells["A4"].PutValue("Q3");
            sheet.Cells["B4"].PutValue(180);
            sheet.Cells["A5"].PutValue("Q4");
            sheet.Cells["B5"].PutValue(200);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B5", true);
            chart.NSeries.CategoryData = "A2:A5";

            // Apply a texture fill to the chart area using a wood grain image
            // Ensure the image file exists in the same folder as the executable
            string imagePath = "woodgrain.png";
            if (!File.Exists(imagePath))
            {
                Console.WriteLine($"Image file '{imagePath}' not found. Please place the wood grain image in the executable directory.");
                return;
            }

            // Load the image bytes
            byte[] imageBytes = File.ReadAllBytes(imagePath);

            // Set the fill type to texture and assign the image data
            chart.ChartArea.Area.FillFormat.FillType = FillType.Texture;
            chart.ChartArea.Area.FillFormat.TextureFill.ImageData = imageBytes;

            // Optional: adjust chart area size/position if desired
            chart.ChartArea.X = 20;
            chart.ChartArea.Y = 20;
            chart.ChartArea.Width = 5000;
            chart.ChartArea.Height = 3000;

            // Save the workbook
            string outputPath = "ChartWithWoodTexture.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
