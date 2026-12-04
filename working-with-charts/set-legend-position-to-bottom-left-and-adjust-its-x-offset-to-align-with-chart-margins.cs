// Title: How to place a chart legend at the bottom‑left and align its X offset with the plot area using Aspose.Cells for .NET
// Common Searches: Aspose.Cells set chart legend to bottom left and align with plot area | C# adjust legend X position to match chart margins in Aspose.Cells | move chart legend to bottom left corner using Aspose.Cells .NET API | align bottom legend X coordinate with plot area in Aspose.Cells chart | Aspose.Cells chart legend positioning bottom left offset example
// Tags: chart legend positioning Aspose.Cells | bottom left legend alignment .NET | legend X offset plot area Aspose.Cells | column chart legend configuration Aspose.Cells | set legend position bottom Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LegendPositionDemo
{
    // The example creates a workbook, adds a column chart with sample data, sets the legend's Position to Bottom, aligns the legend's X coordinate to the PlotArea's X value (optionally adding a pixel margin), enables the legend, and saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // Populate some sample data for the chart
            // ------------------------------------------------------------
            sheet.Cells["A1"].PutValue("Category");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["A4"].PutValue("Cherry");

            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["B3"].PutValue(80);
            sheet.Cells["B4"].PutValue(150);

            // ------------------------------------------------------------
            // Add a column chart
            // ------------------------------------------------------------
            // Parameters: chart type, upper‑left row, upper‑left column,
            // lower‑right row, lower‑right column
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];

            // Set the data range for the chart
            chart.NSeries.Add("B2:B4", true);          // Values
            chart.NSeries.CategoryData = "A2:A4";     // Categories

            // ------------------------------------------------------------
            // Configure the legend
            // ------------------------------------------------------------
            // 1. Position the legend at the bottom of the chart.
            chart.Legend.Position = LegendPositionType.Bottom;

            // 2. Align the legend with the left edge of the chart's plot area.
            //    For a bottom‑positioned legend, the X property is effective.
            //    We use the PlotArea's X coordinate (in pixels) as the reference.
            //    PlotArea inherits from ChartFrame, which exposes the X property.
            chart.Legend.X = chart.PlotArea.X;

            // Optional: fine‑tune the offset if needed (e.g., add a small margin)
            // chart.Legend.X += 10; // uncomment to add 10‑pixel left margin

            // ------------------------------------------------------------
            // Additional optional styling (not required for the task)
            // ------------------------------------------------------------
            chart.Title.Text = "Fruit Quantity";
            chart.ShowLegend = true;

            // ------------------------------------------------------------
            // Save the workbook
            // ------------------------------------------------------------
            string outputPath = "LegendBottomLeftDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'. Legend is positioned at the bottom left and aligned with chart margins.");
        }
    }
}
