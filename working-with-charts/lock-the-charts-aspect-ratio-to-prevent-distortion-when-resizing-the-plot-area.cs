// Title: How to lock a chart’s plot area aspect ratio in Aspose.Cells for C# to avoid distortion when resizing
// Common Searches: Aspose.Cells C# lock chart plot area aspect ratio | prevent chart distortion on resize using Aspose.Cells | set fixed width height ratio for Aspose.Cells chart plot area | disable automatic sizing of chart plot area in Aspose.Cells .NET | maintain 4:3 aspect ratio for column chart with Aspose.Cells
// Tags: chart plot area aspect ratio Aspose.Cells | manual plot area dimensions C# | automatic plot area sizing off .NET | column chart fixed ratio Aspose.Cells | chart resize distortion avoidance Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace AsposeCellsChartAspectRatioLock
{
    // Creates a new workbook, adds sample data, inserts a column chart, disables automatic plot‑area sizing, defines a 4:3 aspect ratio, manually sets width and height to preserve the ratio, and saves the file as ChartAspectRatioLocked.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "ChartAspectRatioLocked.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // ------------------------------------------------------------
            // 1. Populate sample data for the chart
            // ------------------------------------------------------------
            worksheet.Cells["A1"].PutValue("Category");
            worksheet.Cells["B1"].PutValue("Value");
            worksheet.Cells["A2"].PutValue("A");
            worksheet.Cells["A3"].PutValue("B");
            worksheet.Cells["A4"].PutValue("C");
            worksheet.Cells["B2"].PutValue(10);
            worksheet.Cells["B3"].PutValue(20);
            worksheet.Cells["B4"].PutValue(30);

            // ------------------------------------------------------------
            // 2. Add a column chart
            // ------------------------------------------------------------
            // Parameters: chart type, upper‑left row, upper‑left column,
            // lower‑right row, lower‑right column
            int chartIndex = worksheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = worksheet.Charts[chartIndex];

            // Set the data source for the chart
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // ------------------------------------------------------------
            // 3. Lock the aspect ratio of the plot area
            // ------------------------------------------------------------
            // Aspose.Cells does not expose a direct "LockAspectRatio" property.
            // The same effect can be achieved by:
            //   a) Disabling automatic sizing of the plot area.
            //   b) Storing the desired width‑to‑height ratio.
            //   c) Whenever the plot area size is changed, enforce the ratio.
            //
            // For this demo we set a fixed ratio (e.g., 4:3) and then resize
            // the plot area while preserving that ratio.

            PlotArea plotArea = chart.PlotArea;

            // a) Turn off automatic sizing so manual dimensions are respected
            plotArea.IsAutomaticSize = false;

            // b) Define the desired aspect ratio (Width / Height)
            const double aspectRatio = 4.0 / 3.0; // 4:3 ratio

            // c) Set an initial size that respects the ratio
            // The size values are in 1/4000 of the chart area.
            // We'll use 3000 (width) and compute height accordingly.
            int initialWidth = 3000;
            int initialHeight = (int)(initialWidth / aspectRatio);

            plotArea.Width = initialWidth;
            plotArea.Height = initialHeight;

            // Demonstrate that the ratio is preserved after a manual resize.
            // Suppose we want to change the width to 4000; we recompute height.
            int newWidth = 4000;
            int newHeight = (int)(newWidth / aspectRatio);
            plotArea.Width = newWidth;
            plotArea.Height = newHeight;

            // Optional: Show the computed values in the console
            Console.WriteLine($"PlotArea Width  : {plotArea.Width}");
            Console.WriteLine($"PlotArea Height : {plotArea.Height}");
            Console.WriteLine($"Aspect Ratio    : {(double)plotArea.Width / plotArea.Height:0.##}");

            // ------------------------------------------------------------
            // 4. Save the workbook
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
    }
}
