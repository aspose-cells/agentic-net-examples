// Title: Apply a picture texture fill to a chart plot area with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set image as plot area background for Excel chart | How to apply a texture fill to a chart plot area using Aspose.Cells | C# example for custom plot area dimensions and picture fill in Aspose.Cells | Add picture fill to chart plot area with Aspose.Cells .NET | Use Aspose.Cells to set chart plot area image fill and scaling
// Tags: plot area image fill Aspose.Cells | chart background texture C# | custom plot area size Aspose.Cells | Aspose.Cells chart area fill format | Excel chart plot area picture fill .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The sample loads a PNG file, creates a workbook with sample data, adds a column chart, disables automatic sizing for the PlotArea, sets explicit width and height, applies the image as a texture fill to the PlotArea, optionally adjusts the scaling factor, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        // Path to the picture that will be used as the plot area fill.
        string picturePath = "plotBackground.png";

        if (!File.Exists(picturePath))
        {
            Console.WriteLine($"Error: Picture file \"{picturePath}\" not found.");
            return;
        }

        try
        {
            // Load the picture into a byte array.
            byte[] pictureBytes = File.ReadAllBytes(picturePath);

            // Create a new workbook.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // -------------------------------------------------
            // Populate sample data for the chart.
            // -------------------------------------------------
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // -------------------------------------------------
            // Add a column chart.
            // -------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart.
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // -------------------------------------------------
            // Configure the PlotArea to use a picture fill.
            // -------------------------------------------------
            PlotArea plotArea = chart.PlotArea;

            // Disable automatic sizing so that manual dimensions are respected.
            plotArea.IsAutomaticSize = false;
            plotArea.Width = 3000;   // Width in points (1/4000 of chart area unit)
            plotArea.Height = 2000;  // Height in points

            // Apply picture fill using Texture fill type.
            plotArea.Area.FillFormat.FillType = FillType.Texture;
            plotArea.Area.FillFormat.TextureFill.ImageData = pictureBytes;

            // Optional: control how the picture is scaled inside the plot area.
            // 1.0 = original size, >1.0 = enlarged, <1.0 = reduced.
            plotArea.Area.FillFormat.Scale = 1.0;

            // -------------------------------------------------
            // Save the workbook.
            // -------------------------------------------------
            string outputPath = "ChartWithPlotAreaPictureFill.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while creating the chart:");
            Console.WriteLine(ex.Message);
        }
    }
}
