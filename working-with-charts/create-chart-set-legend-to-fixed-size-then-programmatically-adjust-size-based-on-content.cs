// Title: Create a column chart in Aspose.Cells for .NET and programmatically resize the legend based on series names
// Common Searches: Aspose.Cells C# set legend size manually and adjust it according to series text | Calculate legend width ratio from longest series name in Aspose.Cells chart | Programmatically change legend height in a column chart using Aspose.Cells .NET | Disable automatic legend sizing and set custom dimensions in Aspose.Cells | Resize chart legend dynamically based on number of series with Aspose.Cells C#
// Tags: Aspose.Cells column chart legend manual dimensions | Aspose.Cells legend width ratio based on series name length | Aspose.Cells legend height scaling with series count | Aspose.Cells set legend position right side | Aspose.Cells chart legend size customization

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds sample data, and inserts a column chart. It disables the legend's automatic sizing, sets an initial fixed size, then computes optimal width and height ratios from the longest series name and the total number of series. The calculated ratios are applied to the legend, and the workbook is saved as an XLSX file.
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

            // Populate sample data for the chart
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Series1");
            cells["C1"].PutValue("LongSeriesName2");
            cells["D1"].PutValue("S3");

            cells["A2"].PutValue("A");
            cells["B2"].PutValue(10);
            cells["C2"].PutValue(15);
            cells["D2"].PutValue(20);

            cells["A3"].PutValue("B");
            cells["B3"].PutValue(20);
            cells["C3"].PutValue(25);
            cells["D3"].PutValue(30);

            cells["A4"].PutValue("C");
            cells["B4"].PutValue(30);
            cells["C4"].PutValue(35);
            cells["D4"].PutValue(40);

            // Add a column chart to the worksheet
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:D4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";      // Categories

            // Access the legend
            Legend legend = chart.Legend;

            // 1. Set legend to a fixed size (disable automatic sizing)
            legend.IsAutomaticSize = false;
            legend.Position = LegendPositionType.Right;
            // Initial fixed size as a ratio of the chart area
            legend.WidthRatioToChart = 0.20;   // 20% of chart width
            legend.HeightRatioToChart = 0.15;  // 15% of chart height

            // 2. Programmatically adjust legend size based on its content
            // Determine the longest series name length
            int maxNameLength = 0;
            foreach (Series series in chart.NSeries)
            {
                string name = series.Name ?? string.Empty;
                if (name.Length > maxNameLength)
                    maxNameLength = name.Length;
            }

            // Heuristic: each character needs roughly 0.015 of chart width
            double calculatedWidthRatio = Math.Min(0.40, 0.10 + maxNameLength * 0.015);
            // Height based on number of series (each entry ~0.03 of chart height)
            double calculatedHeightRatio = Math.Min(0.50, chart.NSeries.Count * 0.03 + 0.05);

            // Apply the calculated ratios
            legend.WidthRatioToChart = calculatedWidthRatio;
            legend.HeightRatioToChart = calculatedHeightRatio;

            Console.WriteLine($"Adjusted legend size -> WidthRatio: {legend.WidthRatioToChart:F3}, HeightRatio: {legend.HeightRatioToChart:F3}");

            // Save the workbook
            string outputPath = "ChartWithDynamicLegend.xlsx";

            // Ensure the directory exists before saving
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
