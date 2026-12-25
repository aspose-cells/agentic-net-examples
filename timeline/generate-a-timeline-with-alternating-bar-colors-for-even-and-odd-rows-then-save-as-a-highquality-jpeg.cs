using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace TimelineChartExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data: dates in column A and values in column B
                sheet.Cells["A1"].PutValue("Date");
                sheet.Cells["B1"].PutValue("Value");

                DateTime startDate = new DateTime(2023, 1, 1);
                for (int i = 0; i < 10; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(startDate.AddDays(i));
                    sheet.Cells[i + 1, 1].PutValue(100 + i * 20);
                }

                // Add a column chart (used as a timeline representation)
                int chartIndex = sheet.Charts.Add(ChartType.Column, 12, 0, 30, 8);
                Chart timelineChart = sheet.Charts[chartIndex];

                // Set the data range for the chart (including headers)
                timelineChart.SetChartDataRange("A1:B11", true);

                // The chart automatically creates a series from the range.
                // No need to set CategoryData and Values explicitly.

                // Apply alternating bar colors for even and odd data points
                Color evenColor = Color.FromArgb(79, 129, 189); // Light blue
                Color oddColor = Color.FromArgb(192, 80, 77);   // Light red

                int pointCount = timelineChart.NSeries[0].Points.Count;
                for (int i = 0; i < pointCount; i++)
                {
                    ChartPoint point = timelineChart.NSeries[0].Points[i];
                    point.Area.ForegroundColor = (i % 2 == 0) ? evenColor : oddColor;
                }

                // Prepare high‑quality JPEG rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Quality = 100
                };

                string outputPath = "TimelineChartHighQuality.jpg";

                // Render the chart to a JPEG file using the options
                timelineChart.ToImage(outputPath, imgOptions);

                Console.WriteLine($"Timeline chart saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the timeline chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}