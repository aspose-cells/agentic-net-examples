// Title: Export an Aspose.Cells chart to a high‑resolution anti‑aliased PNG in C#
// Common Searches: c# export aspocells chart to high resolution png | aspocells how to increase chart dpi for png output | enable anti aliasing for chart image export using aspocells .net | render column chart as anti‑aliased png with aspocells | set image resolution when saving chart to png in aspocells c#
// Tags: chart export high resolution png aspocells | ImageOrPrintOptions dpi setting c# | aspocells chart rendering anti aliasing | export column chart to png .net | set chart image resolution aspocells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsChartAntiAliasing
{
    // The example creates a workbook, adds sample data and a column chart, then uses ImageOrPrintOptions with 300 DPI horizontal and vertical resolution to render the chart to a PNG file. Aspose.Cells applies anti‑aliasing automatically during rendering, so increasing the DPI yields a sharper, smoother chart image.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output PNG file
                string outputPngPath = Path.Combine(Environment.CurrentDirectory, "HighResolutionChart.png");

                // Ensure the output directory exists
                string? outputDir = Path.GetDirectoryName(outputPngPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Alpha");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Beta");
                sheet.Cells["B3"].PutValue(70);
                sheet.Cells["A4"].PutValue("Gamma");
                sheet.Cells["B4"].PutValue(55);
                sheet.Cells["A5"].PutValue("Delta");
                sheet.Cells["B5"].PutValue(90);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart
                chart.SetChartDataRange("A1:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Optional: customize chart appearance
                chart.Title.Text = "Sample Column Chart";
                chart.Legend.Position = LegendPositionType.Bottom;

                // Configure image rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png, // Export as PNG
                    HorizontalResolution = 300,                     // 300 DPI horizontal
                    VerticalResolution = 300,                       // 300 DPI vertical
                    Transparent = false                             // Opaque background (optional)
                    // SmoothingMode property is not available in this version; default rendering is used.
                };

                // Render the chart to a high‑resolution PNG
                chart.ToImage(outputPngPath, imgOptions);

                Console.WriteLine("Chart successfully rendered to high‑resolution PNG at:");
                Console.WriteLine(outputPngPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while rendering the chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
