// Title: Automatically resize radar chart data label shapes for long category names using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# how to make radar chart data labels resize to fit long category text | set IsResizeShapeToFitText on chart points in Aspose.Cells radar chart | auto scaling font for radar chart data labels with long category names in .NET | adjust radar chart label shape size automatically using Aspose.Cells API | C# example of enabling automatic data label shape resizing in Excel radar chart
// Tags: radar chart data label auto resize Aspose.Cells | IsResizeShapeToFitText chart point setting | auto scale font for chart labels Aspose.Cells | long category names handling in Excel radar chart | data label shape size fit text .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace RadarChartDataLabelResize
{
    // The sample creates a workbook, adds long category names and values, inserts a Radar chart, enables data labels to show category names, and iterates over each chart point to set IsResizeShapeToFitText and AutoScaleFont so the label shapes automatically resize to accommodate the lengthy text, then saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Populate data with long category names (to demonstrate resizing)
            // ------------------------------------------------------------
            // Header row
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["B1"].PutValue("Value");

            // Long category names
            sheet.Cells["A2"].PutValue("Very Long Category Name Number One");
            sheet.Cells["A3"].PutValue("Extremely Lengthy Category Name Two");
            sheet.Cells["A4"].PutValue("Supercalifragilisticexpialidocious Category Three");
            sheet.Cells["A5"].PutValue("Another Incredibly Long Category Name Four");

            // Corresponding values
            sheet.Cells["B2"].PutValue(10);
            sheet.Cells["B3"].PutValue(20);
            sheet.Cells["B4"].PutValue(30);
            sheet.Cells["B5"].PutValue(40);

            // ------------------------------------------------------------
            // Add a Radar chart
            // ------------------------------------------------------------
            // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
            int chartIndex = sheet.Charts.Add(ChartType.Radar, 7, 0, 25, 12);
            Chart radarChart = sheet.Charts[chartIndex];

            // Set the data source for the series
            // The first parameter is the range for Y values; the second (true) indicates that the first column is the category axis
            radarChart.NSeries.Add("B2:B5", true);
            radarChart.NSeries.CategoryData = "A2:A5";

            // ------------------------------------------------------------
            // Configure Data Labels for each point to auto‑resize
            // ------------------------------------------------------------
            // Enable data labels for the series
            Series series = radarChart.NSeries[0];
            series.DataLabels.ShowCategoryName = true;   // Show the long category names
            series.DataLabels.ShowValue = false;        // Value not required for this demo
            series.DataLabels.Position = LabelPositionType.Center; // Position inside the radar point

            // Iterate over each point and enable automatic shape resizing
            foreach (ChartPoint point in series.Points)
            {
                // The DataLabels object for a point inherits from ChartTextFrame,
                // which provides the IsResizeShapeToFitText property.
                point.DataLabels.IsResizeShapeToFitText = true;

                // Optional: allow the font to scale when the shape size changes
                point.DataLabels.AutoScaleFont = true;

                // Optional: set a minimum width/height if you want a baseline size
                // point.DataLabels.Width = 80;   // uncomment to enforce a minimum width
                // point.DataLabels.Height = 30; // uncomment to enforce a minimum height
            }

            // ------------------------------------------------------------
            // Save the workbook
            // ------------------------------------------------------------
            string outputPath = "RadarChart_AutoResizeDataLabels.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
    }
}
