// Title: How to export a column chart with visible data labels to PNG using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells export column chart to PNG with data labels shown | preserve chart data labels when converting to PNG with Aspose.Cells | set ImageOrPrintOptions for high‑resolution PNG output of a chart in Aspose.Cells | chart.ToImage PNG export keeping category and value labels in C# | Aspose.Cells chart image export retaining data label formatting
// Tags: column chart PNG export Aspose.Cells | preserve data label text Aspose.Cells | ImageOrPrintOptions high‑resolution PNG Aspose.Cells | C# Aspose.Cells ToImage with data labels | chart rendering options PNG Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace PreserveChartDataLabels
{
    // The example creates a workbook, fills cells A1:B5 with category and value data, adds a column chart, enables each point's data labels to show both the value and the category name, configures ImageOrPrintOptions for a 300 dpi PNG with a solid background, and calls chart.ToImage to generate a PNG file that retains the data‑label text.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to output PNG file
            string outputPng = Path.Combine(Environment.CurrentDirectory, "ChartWithDataLabels.png");

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(150);
                sheet.Cells["A5"].PutValue("Grape");
                sheet.Cells["B5"].PutValue(60);

                // 3. Add a column chart
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 25, 15);
                Chart chart = sheet.Charts[chartIndex];

                // 4. Set the data range for the chart
                chart.NSeries.Add("B2:B5", true);
                chart.NSeries.CategoryData = "A2:A5";

                // 5. Enable data labels for each point in the series
                // Show the value and the category name to retain full context
                Series series = chart.NSeries[0];
                foreach (ChartPoint point in series.Points)
                {
                    point.DataLabels.ShowValue = true;
                    point.DataLabels.ShowCategoryName = true;
                    // Optional: customize label appearance
                    point.DataLabels.Font.Size = 10;
                    point.DataLabels.Font.Color = System.Drawing.Color.Black;
                }

                // 6. Configure image options to produce a PNG
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    // Ensure high resolution for better readability of labels
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    // Keep background white (transparent background may hide labels on some viewers)
                    Transparent = false
                };

                // 7. Convert the chart to PNG while preserving data labels
                // Using the overload that accepts ImageOrPrintOptions ensures all settings are applied
                chart.ToImage(outputPng, imgOptions);

                Console.WriteLine($"Chart image saved successfully to: {outputPng}");
            }
            catch (Exception ex)
            {
                // Report any errors without suppressing them
                Console.WriteLine("An error occurred while creating the chart image:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
