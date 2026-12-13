// Title: Render a Modified Excel Chart to a PNG File Using Aspose.Cells in C#
// Common Searches: how to export a modified Excel chart as PNG with Aspose.Cells C# | Aspose.Cells C# render chart to high resolution PNG image | save chart image to output folder using Aspose.Cells .NET | change chart title and series color then export to PNG in C# | ImageOrPrintOptions settings for PNG export of Excel chart Aspose
// Tags: Aspose.Cells render chart to PNG | C# modify Excel chart title | ImageOrPrintOptions PNG configuration .NET | export Excel chart as image file | save chart image to output directory

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Required for ImageType enum

namespace AsposeCellsChartRender
{
    // The example loads or creates an Excel workbook, adds sample data and a column chart if needed, updates the chart title, series color, and legend position, then uses ImageOrPrintOptions to render the chart as a high‑resolution PNG and saves the image to a designated output folder.
    class Program
    {
        static void Main(string[] args)
        {
            // Define paths
            string inputFile = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputDir = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output");
            string outputFile = Path.Combine(outputDir, "ModifiedChart.png");

            try
            {
                // Ensure output directory exists
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                Workbook workbook;

                // Load existing workbook or create a new one with sample data and a chart
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];

                    // Populate sample data
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(30);
                    sheet.Cells["A3"].PutValue("Orange");
                    sheet.Cells["B3"].PutValue(45);
                    sheet.Cells["A4"].PutValue("Banana");
                    sheet.Cells["B4"].PutValue(25);

                    // Add a column chart
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";

                    // Save the workbook for future runs
                    workbook.Save(inputFile);
                }

                // Access the first worksheet and its first chart
                Worksheet worksheet = workbook.Worksheets[0];
                if (worksheet.Charts.Count == 0)
                {
                    Console.WriteLine("No charts found in the worksheet. Exiting.");
                    return;
                }

                Chart targetChart = worksheet.Charts[0];

                // ----- Modify the chart -----
                targetChart.Title.Text = "Modified Chart";

                // Change the first series color to Red
                if (targetChart.NSeries.Count > 0)
                {
                    Series firstSeries = targetChart.NSeries[0];
                    firstSeries.Area.ForegroundColor = Color.Red;
                }

                // Adjust legend position
                targetChart.Legend.Position = LegendPositionType.Bottom;

                // ----- Render the chart to PNG -----
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,          // Use the correct ImageType enum
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    Transparent = false                 // Ensure background is white for PNG
                };

                // Render and save the chart image
                targetChart.ToImage(outputFile, imgOptions);

                Console.WriteLine($"Chart rendered successfully to: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
