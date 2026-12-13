// Title: Create a column chart in Aspose.Cells (C#) with the legend at the bottom and shift it upward using X/Y ratio offsets
// Common Searches: Aspose.Cells C# set chart legend to bottom and adjust position with XRatioToChart | move chart legend upward in Aspose.Cells using YRatioToChart offset | C# Aspose.Cells column chart legend not docked positioning example | center chart legend horizontally in Aspose.Cells C# | Aspose.Cells shift legend away from bottom edge using ratio values
// Tags: Aspose.Cells column chart legend positioning | Aspose.Cells XRatioToChart usage | Aspose.Cells YRatioToChart offset | Aspose.Cells legend not docked mode | Aspose.Cells chart customization C#

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace ChartLegendShiftDemo
{
    // The example creates a workbook, adds sample data, inserts a column chart, places the legend at the bottom, disables automatic sizing, switches the legend to non‑docked mode, centers it horizontally with XRatioToChart, and moves it upward by a fixed YRatioToChart offset before saving the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Output file path
            const string outputPath = "ChartWithShiftedLegend.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // Populate sample data for the chart
                // -------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["B3"].PutValue(45);
                sheet.Cells["B4"].PutValue(25);

                // -------------------------------------------------
                // Add a column chart to the worksheet
                // -------------------------------------------------
                // Parameters: chart type, upper‑left row, upper‑left column, lower‑right row, lower‑right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories
                chart.Title.Text = "Fruit Sales";

                // -------------------------------------------------
                // Configure the legend and shift it upward
                // -------------------------------------------------
                Legend legend = chart.Legend;

                // Place the legend at the bottom initially
                legend.Position = LegendPositionType.Bottom;

                // Disable automatic sizing so we can move it manually
                legend.IsAutomaticSize = false;

                // Switch to a non‑docked mode to make X/Y (ratio) effective
                legend.Position = LegendPositionType.NotDocked;

                // Define a fixed upward offset (as a fraction of the chart height)
                // 0.02 ≈ 2 % of the chart height, which is roughly 20 points for a typical chart
                const double offsetRatio = 0.02;

                // Center the legend horizontally
                // XRatio is the left‑edge position relative to chart width (0‑1)
                // Center = 0.5 – (legend width / 2)
                double centeredX = 0.5 - (legend.WidthRatioToChart / 2.0);
                legend.XRatioToChart = centeredX;

                // Position the legend near the bottom and then move it up by the offset
                // YRatio is the top‑edge position relative to chart height (0‑1)
                // Bottom edge ≈ 1.0, so we start slightly below the bottom (e.g., 0.95) and subtract the offset
                double baseY = 0.95;
                legend.YRatioToChart = baseY - offsetRatio;

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
