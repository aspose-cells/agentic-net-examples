using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["A4"].PutValue("C");
            worksheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // The chart is stored as a shape; retrieve it
            Shape chartShape = worksheet.Shapes[0];

            // Configure image options for a 200x150 thumbnail
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions();
            imgOptions.ImageType = Aspose.Cells.Drawing.ImageType.Png;
            // SetDesiredSize(width, height, keepAspectRatio)
            imgOptions.SetDesiredSize(200, 150, false);

            // Render the chart to a PNG image using the options
            using (MemoryStream ms = new MemoryStream())
            {
                chartShape.ToImage(ms, imgOptions);
                File.WriteAllBytes("chart_thumbnail.png", ms.ToArray());
            }

            Console.WriteLine("Chart thumbnail generated successfully: chart_thumbnail.png (200x150)");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("Failed to generate chart thumbnail: " + ex.Message);
        }
    }
}