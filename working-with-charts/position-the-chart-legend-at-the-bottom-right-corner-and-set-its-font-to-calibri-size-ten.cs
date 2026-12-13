// Title: How to position a chart legend at the bottom‑right and set its font to Calibri 10 using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# place chart legend in bottom right corner | set legend font to Calibri size 10 in an Aspose.Cells chart | adjust legend X and Y coordinates for bottom‑right placement in .NET | manual sizing of chart legend with Aspose.Cells API | move chart legend to plot area bottom right using Aspose.Cells
// Tags: bottom‑right legend placement Aspose.Cells | Calibri font setting for chart legend Aspose.Cells | manual legend sizing with offsets Aspose.Cells | column chart legend layout customization .NET | Aspose.Cells legend position and size API

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLegendCustomization
{
    // The example creates a workbook, adds a column chart, manually sizes the legend, moves it to the bottom‑right of the plot area using X/Y offsets, applies Calibri 10 font to the legend, ensures it is visible, and saves the file as ChartLegendBottomRight.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // ------------------------------
                // Legend customization
                // ------------------------------

                // Access the legend object
                Legend legend = chart.Legend;

                // Position the legend at the bottom‑right corner.
                // The enum does not contain BottomRight, so use Bottom and adjust offsets.
                legend.Position = LegendPositionType.Bottom;
                legend.IsAutomaticSize = false;          // Enable manual sizing
                legend.Width = 200;                      // Desired width
                legend.Height = 50;                      // Desired height

                // Move the legend to the right side of the plot area.
                // X and Y are expressed in points (1/4000 of the chart area).
                legend.X = chart.PlotArea.Width - legend.Width - 10;   // 10‑point margin
                legend.Y = chart.PlotArea.Height - legend.Height - 10; // 10‑point margin

                // Set the legend font to Calibri, size 10
                legend.Font.Name = "Calibri";
                legend.Font.Size = 10;

                // Ensure the legend is visible
                legend.IsDeleted = false;

                // Save the workbook
                string outputPath = "ChartLegendBottomRight.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the chart legend:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
