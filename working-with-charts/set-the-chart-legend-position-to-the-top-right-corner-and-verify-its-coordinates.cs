// Title: Set a chart legend to the top‑right corner and verify its X/Y coordinates with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set chart legend position to top right | calculate legend X coordinate from chart width using Aspose.Cells | programmatically verify legend placement coordinates in an Aspose.Cells chart | disable automatic legend sizing and assign custom width height in Aspose.Cells .NET | save workbook after adjusting chart legend location with Aspose.Cells
// Tags: chart legend custom positioning Aspose.Cells | set legend X Y properties .NET | disable legend automatic size Aspose.Cells | top right legend placement chart | retrieve chart area dimensions Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsLegendPositionDemo
{
    // The example creates a workbook, adds a column chart with sample data, disables the legend's automatic sizing, assigns a fixed width and height, positions the legend at the chart's top‑right by setting X = chart width – legend width and Y = 0, prints the calculated dimensions and verifies the coordinates against expected values, and finally saves the file as an XLSX workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["B4"].PutValue(30);

                // 3. Add a column chart to the worksheet
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // 5. Configure the legend
                Legend legend = chart.Legend;

                // Disable automatic sizing to work with explicit dimensions
                legend.IsAutomaticSize = false;

                // Set a reasonable size for the legend (in points)
                legend.Width = 150;   // width of the legend box
                legend.Height = 80;   // height of the legend box

                // Position the legend at the top‑right corner of the chart area
                legend.Position = LegendPositionType.Right;

                // Retrieve chart area dimensions (in points)
                double chartWidth = chart.ChartArea.Width;
                double chartHeight = chart.ChartArea.Height;

                // Place legend at top‑right: X = chartWidth - legend.Width, Y = 0
                // Legend.X/Y expect integer values, so cast appropriately
                legend.X = (int)(chartWidth - legend.Width);
                legend.Y = 0;

                // 6. Verify the legend coordinates
                double legendX = legend.X;
                double legendY = legend.Y;
                double legendWidth = legend.Width;
                double legendHeight = legend.Height;

                Console.WriteLine("Legend Position Verification:");
                Console.WriteLine($"Chart Width:  {chartWidth} points");
                Console.WriteLine($"Chart Height: {chartHeight} points");
                Console.WriteLine($"Legend Width: {legendWidth} points");
                Console.WriteLine($"Legend Height:{legendHeight} points");
                Console.WriteLine($"Legend X (left):   {legendX} points");
                Console.WriteLine($"Legend Y (top):    {legendY} points");

                // Simple sanity check: for Top‑Right the X coordinate should be close to (chartWidth - legendWidth)
                double expectedX = chartWidth - legendWidth;
                double tolerance = 5.0; // points tolerance
                bool xMatches = Math.Abs(legendX - expectedX) <= tolerance;
                bool yMatches = Math.Abs(legendY) <= tolerance; // Y should be near 0 for top alignment

                Console.WriteLine($"Expected X ≈ {expectedX} points (tolerance ±{tolerance})");
                Console.WriteLine($"X matches expectation: {xMatches}");
                Console.WriteLine($"Y matches expectation (≈0): {yMatches}");

                // 7. Save the workbook to verify the visual result
                string outputPath = "ChartLegendTopRight.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
