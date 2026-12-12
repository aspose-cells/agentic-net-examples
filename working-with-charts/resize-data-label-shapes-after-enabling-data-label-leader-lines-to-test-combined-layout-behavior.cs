// Title: Resize data label shapes and enable leader lines in a pie chart using Aspose.Cells for .NET (C#)
// Common Searches: how to set custom width and height for chart data labels in Aspose.Cells C# | enable leader lines for pie chart series and resize data label shapes with Aspose.Cells | disable automatic data label shape resizing in Aspose.Cells and apply background mode | Aspose.Cells C# example for manual sizing of pie chart data labels | change data label position to outside end and adjust label size in .NET chart
// Tags: Aspose.Cells custom label shape dimensions | activate leader lines series Aspose.Cells | override data label auto‑fit behavior Aspose.Cells | apply opaque background to chart data labels Aspose.Cells | pie chart label size configuration XLSX .NET

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ResizeDataLabelShapesDemo
{
    // The C# program creates a new workbook, inserts a pie chart with sample data, enables leader lines for the series, disables automatic resizing of data label shapes, assigns explicit width and height values, sets an opaque background mode, positions the labels outside the slices, and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for a pie chart
                worksheet.Cells["A1"].PutValue("Category");
                worksheet.Cells["A2"].PutValue("Apples");
                worksheet.Cells["A3"].PutValue("Bananas");
                worksheet.Cells["A4"].PutValue("Cherries");
                worksheet.Cells["B1"].PutValue("Value");
                worksheet.Cells["B2"].PutValue(30);
                worksheet.Cells["B3"].PutValue(45);
                worksheet.Cells["B4"].PutValue(25);

                // Add a pie chart to the worksheet
                int chartIndex = worksheet.Charts.Add(ChartType.Pie, 5, 0, 20, 8);
                Chart chart = worksheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Enable leader lines for the series
                Series series = chart.NSeries[0];
                series.HasLeaderLines = true;

                // Customize leader line appearance (optional)
                series.LeaderLines.IsAuto = false;
                series.LeaderLines.Style = LineType.Solid;
                series.LeaderLines.WeightPt = 1.0;
                series.LeaderLines.Color = Color.DarkGray;

                // Access the DataLabels of the series
                DataLabels dataLabels = series.DataLabels;

                // Show values and percentages
                dataLabels.ShowValue = true;
                dataLabels.ShowPercentage = true;

                // Position data labels outside the pie slices
                dataLabels.Position = LabelPositionType.OutsideEnd;

                // Disable automatic resizing of the label shape to fit text
                dataLabels.IsResizeShapeToFitText = false;

                // Set a custom size that is smaller than the default auto‑fit size (points)
                dataLabels.Width = 50;
                dataLabels.Height = 20;

                // Optionally, set a background mode to visualize the shape boundaries
                dataLabels.BackgroundMode = BackgroundMode.Opaque;
                // Note: DataLabels does not have a BackgroundColor property; the background color can be set via the Background object if needed.

                // Save the workbook to a file
                string outputPath = "ResizeDataLabelShapesDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Data label leader lines are enabled, and label shapes have been resized manually.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
