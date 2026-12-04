// Title: Measure Aspose.Cells chart rendering time after disabling data label text wrapping in C#
// Common Searches: how to measure Aspose.Cells chart rendering performance in C# | benchmark chart ToImage execution time after turning off data label wrapping | C# code to time chart image generation with Aspose.Cells | disable data label text wrap and compare chart rendering speed using Aspose.Cells | measure rendering latency of a column chart saved as PNG with Aspose.Cells
// Tags: Aspose.Cells chart rendering performance | data label text wrap disabled Aspose.Cells | chart ToImage timing .NET | column chart PNG generation Aspose.Cells | stopwatch measurement of chart rendering

using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartRenderingPerformance
{
    // The example creates a workbook with sample data, adds a column chart, disables data label text wrapping while assigning a long label, saves the workbook, then reloads it and renders the chart to a PNG file while measuring the elapsed time with a Stopwatch, outputting the rendering duration in milliseconds.
    class Program
    {
        static void Main(string[] args)
        {
            const string workbookPath = "ChartPerformance.xlsx";
            const string chartImagePath = "RenderedChart.png";

            try
            {
                // Create a new workbook and populate sample data
                using (Workbook workbook = new Workbook())
                {
                    Worksheet sheet = workbook.Worksheets[0];

                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["A2"].PutValue("Q1");
                    sheet.Cells["A3"].PutValue("Q2");
                    sheet.Cells["A4"].PutValue("Q3");
                    sheet.Cells["A5"].PutValue("Q4");

                    sheet.Cells["B1"].PutValue("Sales");
                    sheet.Cells["B2"].PutValue(12000);
                    sheet.Cells["B3"].PutValue(15000);
                    sheet.Cells["B4"].PutValue(18000);
                    sheet.Cells["B5"].PutValue(21000);

                    // Add a column chart
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B5", true);
                    chart.NSeries.CategoryData = "A2:A5";

                    // Configure data labels
                    DataLabels dataLabels = chart.NSeries[0].DataLabels;
                    dataLabels.ShowValue = true;               // Ensure labels are visible
                    dataLabels.IsTextWrapped = false;          // Disable wrapping for performance test
                    dataLabels.Text = "This is a very long data label that would normally wrap if enabled";

                    // Save the workbook (optional, just to have a file)
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                }

                // Measure rendering time
                Stopwatch sw = new Stopwatch();
                sw.Start();

                // Load the workbook (ensure the file exists)
                if (!File.Exists(workbookPath))
                    throw new FileNotFoundException($"Workbook file not found: {workbookPath}");

                using (Workbook wb = new Workbook(workbookPath))
                {
                    Worksheet sheet = wb.Worksheets[0];
                    Chart chart = sheet.Charts[0];

                    // Ensure the directory for the image exists
                    string imageDir = Path.GetDirectoryName(Path.GetFullPath(chartImagePath));
                    if (!string.IsNullOrEmpty(imageDir) && !Directory.Exists(imageDir))
                        Directory.CreateDirectory(imageDir);

                    // Render the chart directly to a PNG file
                    chart.ToImage(chartImagePath, ImageType.Png);
                }

                sw.Stop();

                Console.WriteLine("Chart rendering completed.");
                Console.WriteLine($"Rendering time with DataLabels.IsTextWrapped = false: {sw.ElapsedMilliseconds} ms");
                Console.WriteLine($"Workbook saved to: {workbookPath}");
                Console.WriteLine($"Chart image saved to: {chartImagePath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }

            // Keep console window open when run outside of IDE
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
