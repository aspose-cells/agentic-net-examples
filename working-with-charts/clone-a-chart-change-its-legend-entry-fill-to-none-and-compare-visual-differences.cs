using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;

namespace ChartCloneAndCompare
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Input workbook path (provide a valid Excel file with at least one chart)
                string inputPath = "input.xlsx";

                // If the input file does not exist, create a sample workbook with a chart
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure there is at least one chart; if not, create one
                if (sheet.Charts.Count == 0)
                {
                    AddSampleChart(sheet);
                    Console.WriteLine("Sample chart added to the worksheet.");
                }

                // Get the first (original) chart
                Chart originalChart = sheet.Charts[0];

                // Clone the chart by adding a new chart with the same type and data
                int clonedChartIndex = sheet.Charts.Add(
                    originalChart.Type,
                    25, // place cloned chart lower in the sheet
                    0,
                    40,
                    8);
                Chart clonedChart = sheet.Charts[clonedChartIndex];

                // Copy series data from the original chart
                if (originalChart.NSeries.Count > 0)
                {
                    Series srcSeries = originalChart.NSeries[0];
                    clonedChart.NSeries.Add(srcSeries.Values, true);
                    // Copy category data (property belongs to the NSeries collection)
                    clonedChart.NSeries.CategoryData = originalChart.NSeries.CategoryData;
                }

                // Change legend entry fill of the cloned chart to "no fill"
                foreach (Series series in clonedChart.NSeries)
                {
                    LegendEntry legendEntry = series.LegendEntry;
                    legendEntry.IsTextNoFill = true; // Remove text fill
                    legendEntry.BackgroundMode = BackgroundMode.Transparent; // Transparent background
                }

                // Save the workbook containing both charts
                string outputWorkbookPath = "output_with_cloned_chart.xlsx";
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook with cloned chart saved to '{outputWorkbookPath}'.");

                // Render both charts to PNG images for visual comparison
                string originalImagePath = "original_chart.png";
                string clonedImagePath = "cloned_chart.png";

                SaveChartAsImage(originalChart, originalImagePath);
                SaveChartAsImage(clonedChart, clonedImagePath);
                Console.WriteLine($"Original chart image saved to '{originalImagePath}'.");
                Console.WriteLine($"Cloned chart image saved to '{clonedImagePath}'.");

                // Compare the two images byte by byte
                bool imagesIdentical = CompareImagesPixelByPixel(originalImagePath, clonedImagePath);
                Console.WriteLine($"Visual comparison result: {(imagesIdentical ? "IDENTICAL" : "DIFFERENT")}.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }

            // Keep console window open when run outside of debugger
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }

        /// <summary>
        /// Creates a simple workbook with sample data and a column chart.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("Q1");
            ws.Cells["A3"].PutValue("Q2");
            ws.Cells["A4"].PutValue("Q3");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["B3"].PutValue(150);
            ws.Cells["B4"].PutValue(180);

            // Add a column chart
            int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = ws.Charts[chartIdx];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            wb.Save(path);
        }

        /// <summary>
        /// Adds a simple column chart to the provided worksheet (used when no chart exists).
        /// </summary>
        private static void AddSampleChart(Worksheet ws)
        {
            // Ensure there is some data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("Item1");
            ws.Cells["A3"].PutValue("Item2");
            ws.Cells["A4"].PutValue("Item3");
            ws.Cells["B2"].PutValue(10);
            ws.Cells["B3"].PutValue(20);
            ws.Cells["B4"].PutValue(30);

            int chartIdx = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
            Chart chart = ws.Charts[chartIdx];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";
        }

        /// <summary>
        /// Saves a chart as a PNG image.
        /// </summary>
        private static void SaveChartAsImage(Chart chart, string filePath)
        {
            try
            {
                // Directly save the chart image to a file in PNG format
                chart.ToImage(filePath, ImageType.Png);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving chart image: {ex.Message}");
            }
        }

        /// <summary>
        /// Compares two image files byte by byte.
        /// Returns true if they are identical, false otherwise.
        /// </summary>
        private static bool CompareImagesPixelByPixel(string pathA, string pathB)
        {
            if (!File.Exists(pathA) || !File.Exists(pathB))
            {
                Console.WriteLine("One or both image files are missing; cannot compare.");
                return false;
            }

            try
            {
                byte[] bytesA = File.ReadAllBytes(pathA);
                byte[] bytesB = File.ReadAllBytes(pathB);

                if (bytesA.Length != bytesB.Length)
                {
                    Console.WriteLine("Image file sizes differ.");
                    return false;
                }

                for (int i = 0; i < bytesA.Length; i++)
                {
                    if (bytesA[i] != bytesB[i])
                    {
                        Console.WriteLine($"Byte difference at position {i}.");
                        return false;
                    }
                }

                return true;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error comparing images: {ex.Message}");
                return false;
            }
        }
    }
}