using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // Needed for FillType enum

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data for a stacked area chart
            // Categories
            cells["A1"].PutValue("Month");
            cells["A2"].PutValue("Jan");
            cells["A3"].PutValue("Feb");
            cells["A4"].PutValue("Mar");
            cells["A5"].PutValue("Apr");

            // Series 1
            cells["B1"].PutValue("Product A");
            cells["B2"].PutValue(30);
            cells["B3"].PutValue(40);
            cells["B4"].PutValue(20);
            cells["B5"].PutValue(50);

            // Series 2
            cells["C1"].PutValue("Product B");
            cells["C2"].PutValue(20);
            cells["C3"].PutValue(30);
            cells["C4"].PutValue(40);
            cells["C5"].PutValue(30);

            // Add a stacked area chart (use ChartType.AreaStacked)
            int chartIndex = sheet.Charts.Add(ChartType.AreaStacked, 7, 0, 25, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:C5", true);
            chart.NSeries.CategoryData = "A2:A5";

            // Apply semi‑transparent fill to each series
            foreach (Series series in chart.NSeries)
            {
                // Use solid fill with a base color
                series.Area.FillFormat.FillType = FillType.Solid;

                // Example colors – you can change as needed
                if (series.Name == "Product A")
                    series.Area.FillFormat.SolidFill.Color = Color.FromArgb(128, Color.Blue); // 50% transparent
                else
                    series.Area.FillFormat.SolidFill.Color = Color.FromArgb(128, Color.Green); // 50% transparent

                // Set transparency (0 = opaque, 1 = fully transparent)
                series.Area.FillFormat.Transparency = 0.5; // 50% transparent
            }

            // Enable data labels for the first series (you can repeat for others)
            Series firstSeries = chart.NSeries[0];
            firstSeries.DataLabels.ShowValue = true;
            firstSeries.DataLabels.Position = LabelPositionType.Center;

            // Resize each data label shape after the fill is applied
            foreach (ChartPoint point in firstSeries.Points)
            {
                // Disable auto‑fit so we can set a custom size
                point.DataLabels.IsResizeShapeToFitText = false;

                // Set a custom width and height (in points; 1 point ≈ 1/72 inch)
                point.DataLabels.Width = 80;   // adjust as needed
                point.DataLabels.Height = 30;  // adjust as needed

                // Optional: change background to semi‑transparent to match series
                point.DataLabels.BackgroundMode = BackgroundMode.Transparent;
            }

            // Save the workbook
            string outputPath = "StackedAreaChart_WithResizedDataLabels.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}