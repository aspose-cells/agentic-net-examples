// Title: Insert a picture control into an Aspose.Cells chart from a memory stream and set its width to 100 points (C#)
// Common Searches: how to add a picture shape to an Aspose.Cells chart using a MemoryStream in C# | set picture width in points on a chart with Aspose.Cells for .NET | insert PNG image into an Excel chart programmatically with Aspose.Cells | Aspose.Cells chart picture control size adjustment example | C# code to embed an image in a chart and define its dimensions using Aspose.Cells
// Tags: add picture shape to chart Aspose.Cells | chart picture control from memory stream | set picture width points Aspose.Cells | embed PNG in Excel chart C# | Aspose.Cells chart image insertion | configure picture shape dimensions .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// Demonstrates how to create a workbook, add a column chart, decode a base64 PNG, insert the image into the chart as a picture shape via a MemoryStream, set the picture's width to 100 points (height scales automatically), and save the file using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Initialize a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Populate sample data for the chart
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("A");
            sheet.Cells["A3"].PutValue("B");
            sheet.Cells["A4"].PutValue("C");
            sheet.Cells["B1"].PutValue("Value");
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
            Chart chart = sheet.Charts[chartIndex];
            chart.SetChartDataRange("A1:B4", true);

            // Simple 50x50 red PNG (base64 encoded) to use as picture data
            const string redPngBase64 =
                "iVBORw0KGgoAAAANSUhEUgAAADIAAAAyCAIAAACRXR/mAAAAGXRFWHRTb2Z0d2FyZQBBZG9iZSBJbWFnZVJlYWR5ccllPAAAABh0RVh0U29mdHdhcmUAd3d3LmFkb2JlLmNvbS9waG90b3Nob3AgMy4wLjE2M2V4aWQAAABTSURBVHja7cEBDQAAAMKg909tDjegAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAAPwG4AAAZ6cK9gAAAABJRU5ErkJggg==";
            byte[] imageBytes = Convert.FromBase64String(redPngBase64);

            // Add the picture control to the chart using the image stream
            Shape pictureShape;
            using (MemoryStream imgStream = new MemoryStream(imageBytes))
            {
                // Parameters: upperLeftRow, upperLeftColumn, lowerRightRow, lowerRightColumn, pictureStream
                pictureShape = chart.Shapes.AddPicture(0, 0, 0, 0, imgStream);
            }

            // Set the width of the picture to 100 points (height scales proportionally)
            pictureShape.Width = 100;

            // Save the workbook to a file
            string outputPath = "ChartWithPictureControl.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
