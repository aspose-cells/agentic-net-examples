using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace PyramidChartExample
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

                // Populate sample data for the pyramid chart
                // Category names in column A
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["A2"].PutValue("Level 1");
                sheet.Cells["A3"].PutValue("Level 2");
                sheet.Cells["A4"].PutValue("Level 3");
                sheet.Cells["A5"].PutValue("Level 4");

                // Values for each level in column B
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["B2"].PutValue(40);
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["B4"].PutValue(20);
                sheet.Cells["B5"].PutValue(10);

                // Add a Pyramid chart (stacked pyramid) to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Pyramid, 7, 0, 25, 7);
                Chart pyramidChart = sheet.Charts[chartIndex];

                // Set the data range for the chart (including headers)
                pyramidChart.SetChartDataRange("A1:B5", true);

                // Assign distinct colors to each level (series)
                // In a pyramid chart each series corresponds to a level of the pyramid.
                // We'll use a predefined set of colors.
                Color[] levelColors = new Color[]
                {
                    Color.FromArgb(0x4F, 0x81, 0xBD), // Blue
                    Color.FromArgb(0xC0, 0x50, 0x4D), // Red
                    Color.FromArgb(0x9B, 0xBA, 0x59), // Green
                    Color.FromArgb(0xFF, 0xC1, 0x00)  // Gold
                };

                // Ensure we have as many series as levels
                int seriesCount = pyramidChart.NSeries.Count;
                for (int i = 0; i < seriesCount; i++)
                {
                    // Get the series (level) and set its fill color
                    Series series = pyramidChart.NSeries[i];
                    // The Area property controls the fill of the series
                    series.Area.ForegroundColor = levelColors[i % levelColors.Length];
                }

                // Optional: set chart title
                pyramidChart.Title.Text = "Pyramid Chart with Distinct Level Colors";

                // Save the workbook to a file
                string outputPath = "PyramidChart.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Pyramid chart created successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the pyramid chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}