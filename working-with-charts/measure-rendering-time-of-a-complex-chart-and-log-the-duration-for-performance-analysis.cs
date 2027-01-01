// Title: How to measure and log the rendering time of a complex 3D column chart using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells measure chart rendering time with Stopwatch | benchmark Aspose.Cells chart ToImage performance for a 3D column chart | log execution duration of chart rendering to PNG using Aspose.Cells | how to time high‑resolution chart image export in Aspose.Cells .NET | performance testing of complex 3D chart rendering with Aspose.Cells | measure rendering latency of a large‑dataset chart in Aspose.Cells
// Tags: chart rendering timing Aspose.Cells | Aspose.Cells ToImage performance measurement | 3D column chart image export C# | high resolution chart rendering options .NET | stopwatch profiling Aspose.Cells chart | benchmarking chart rendering Aspose.Cells

using System;
using System.Diagnostics;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace ChartRenderTiming
{
    // The example creates a workbook, fills it with 1,000 rows of random data across five series, adds a complex 3‑D column chart, configures 3‑D visual properties and high‑resolution PNG export options, then uses a Stopwatch to time the chart.ToImage call, logs the elapsed milliseconds, and saves both the rendered image and the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Output file for the rendered chart image
            const string outputImagePath = "ComplexChart.png";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and fill it with a large data set
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                const int rowCount = 1000;      // Number of data rows
                const int seriesCount = 5;      // Number of series (columns) besides the category column

                // Header row
                sheet.Cells[0, 0].PutValue("Category");
                for (int s = 0; s < seriesCount; s++)
                {
                    sheet.Cells[0, s + 1].PutValue($"Series{s + 1}");
                }

                // Populate random data
                Random rnd = new Random();
                for (int r = 1; r <= rowCount; r++)
                {
                    sheet.Cells[r, 0].PutValue($"Item{r}");
                    for (int s = 0; s < seriesCount; s++)
                    {
                        sheet.Cells[r, s + 1].PutValue(rnd.NextDouble() * 100);
                    }
                }

                // -----------------------------------------------------------------
                // 2. Add a complex 3‑D column chart that uses the data above
                // -----------------------------------------------------------------
                // Chart position: rows 5‑30, columns 0‑10 (adjust as needed)
                int chartIndex = sheet.Charts.Add(ChartType.Column3D, 5, 0, 30, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Add each series to the chart
                for (int s = 0; s < seriesCount; s++)
                {
                    // Convert column index to Excel column letters (B, C, …)
                    string colLetter = CellsHelper.ColumnIndexToName(s + 1);
                    string dataRange = $"{colLetter}2:{colLetter}{rowCount + 1}";
                    chart.NSeries.Add(dataRange, true);
                    chart.NSeries[chart.NSeries.Count - 1].Name = $"Series{s + 1}";
                }

                // Category (X‑axis) data
                chart.NSeries.CategoryData = $"A2:A{rowCount + 1}";

                // Make the chart visually complex
                chart.Elevation = 30;          // Tilt of the 3‑D view
                chart.DepthPercent = 150;      // Depth of the 3‑D chart
                chart.GapDepth = 150;          // Gap between series in depth
                chart.GapWidth = 150;          // Gap between columns in a series
                chart.AutoScaling = true;      // Let Excel auto‑scale the chart

                // -----------------------------------------------------------------
                // 3. Prepare image rendering options
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 4. Measure rendering time
                // -----------------------------------------------------------------
                Stopwatch sw = Stopwatch.StartNew();
                try
                {
                    // Render the chart directly to an image file
                    chart.ToImage(outputImagePath, imgOptions);
                    sw.Stop();

                    Console.WriteLine($"Chart rendered successfully to \"{outputImagePath}\".");
                    Console.WriteLine($"Rendering duration: {sw.Elapsed.TotalMilliseconds} ms");
                }
                catch (Exception ex)
                {
                    sw.Stop();
                    Console.WriteLine($"Error during chart rendering: {ex.Message}");
                    Console.WriteLine($"Elapsed time before failure: {sw.Elapsed.TotalMilliseconds} ms");
                }

                // -----------------------------------------------------------------
                // 5. (Optional) Save the workbook for verification
                // -----------------------------------------------------------------
                workbook.Save("ComplexChartWorkbook.xlsx");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
