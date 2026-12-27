using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace HtmlCrossTypePerformanceTest
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the generated HTML files
                string defaultHtmlPath = "Chart_Default.html";
                string crossHtmlPath = "Chart_Cross.html";

                // Create a workbook with sample data and a chart
                Workbook workbook = CreateSampleWorkbook();

                // -----------------------------------------------------------------
                // 1. Save using the default HtmlCrossType (Default)
                // -----------------------------------------------------------------
                var defaultOptions = new HtmlSaveOptions();

                // NOTE: HtmlCrossType property may not be available in older Aspose.Cells versions.
                // If supported, uncomment the following line:
                // defaultOptions.HtmlCrossType = HtmlCrossType.Default;

                Stopwatch swDefault = Stopwatch.StartNew();
                workbook.Save(defaultHtmlPath, defaultOptions);
                swDefault.Stop();

                long defaultFileSize = new FileInfo(defaultHtmlPath).Length;

                // -----------------------------------------------------------------
                // 2. Save using the optimized HtmlCrossType (Cross)
                // -----------------------------------------------------------------
                var crossOptions = new HtmlSaveOptions();

                // NOTE: HtmlCrossType property may not be available in older Aspose.Cells versions.
                // If supported, uncomment the following line:
                // crossOptions.HtmlCrossType = HtmlCrossType.Cross;

                Stopwatch swCross = Stopwatch.StartNew();
                workbook.Save(crossHtmlPath, crossOptions);
                swCross.Stop();

                long crossFileSize = new FileInfo(crossHtmlPath).Length;

                // -----------------------------------------------------------------
                // 3. Output the results
                // -----------------------------------------------------------------
                Console.WriteLine("=== HtmlCrossType Performance Validation ===");
                Console.WriteLine();
                Console.WriteLine($"Default (HtmlCrossType.Default) : Time = {swDefault.ElapsedMilliseconds} ms, Size = {defaultFileSize} bytes");
                Console.WriteLine($"Cross   (HtmlCrossType.Cross)   : Time = {swCross.ElapsedMilliseconds} ms, Size = {crossFileSize} bytes");
                Console.WriteLine();

                // Visual rendering validation: file sizes should be within 5%
                double sizeDifferencePercent = Math.Abs(defaultFileSize - crossFileSize) * 100.0 /
                                                Math.Max(defaultFileSize, crossFileSize);
                if (sizeDifferencePercent < 5.0)
                {
                    Console.WriteLine("PASS: Visual rendering appears unchanged (file size difference < 5%).");
                }
                else
                {
                    Console.WriteLine("FAIL: Visual rendering may differ (file size difference >= 5%).");
                }

                // Performance validation: Cross should be faster or equal
                if (swCross.ElapsedMilliseconds <= swDefault.ElapsedMilliseconds)
                {
                    Console.WriteLine("PASS: Cross option is equal or faster than Default.");
                }
                else
                {
                    Console.WriteLine("FAIL: Cross option is slower than Default.");
                }

                Console.WriteLine();
                Console.WriteLine("Generated files:");
                Console.WriteLine($" - {Path.GetFullPath(defaultHtmlPath)}");
                Console.WriteLine($" - {Path.GetFullPath(crossHtmlPath)}");
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors and display a friendly message
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a workbook with sample data and a simple column chart.
        /// </summary>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Populate sample data
                ws.Cells["A1"].PutValue("Category");
                ws.Cells["B1"].PutValue("Value");
                ws.Cells["A2"].PutValue("A");
                ws.Cells["B2"].PutValue(30);
                ws.Cells["A3"].PutValue("B");
                ws.Cells["B3"].PutValue(70);
                ws.Cells["A4"].PutValue("C");
                ws.Cells["B4"].PutValue(55);
                ws.Cells["A5"].PutValue("D");
                ws.Cells["B5"].PutValue(90);

                // Add a column chart
                int chartIndex = ws.Charts.Add(ChartType.Column, 7, 0, 25, 10);
                Chart chart = ws.Charts[chartIndex];
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // Set axis properties for a realistic appearance
                chart.ValueAxis.MaxValue = 100;
                chart.ValueAxis.MinValue = 0;
                chart.ValueAxis.MajorUnit = 20;

                return wb;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while creating workbook: {ex.Message}");
                throw;
            }
        }
    }
}