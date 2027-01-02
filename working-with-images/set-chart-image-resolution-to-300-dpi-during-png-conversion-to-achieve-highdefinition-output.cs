using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;          // Required for Chart and ChartType
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace ChartImageResolutionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input workbook path (use first argument or default)
                string inputPath = args.Length > 0 ? args[0] : "input.xlsx";

                Workbook workbook;
                Worksheet sheet;

                if (File.Exists(inputPath))
                {
                    // Load existing workbook
                    workbook = new Workbook(inputPath);
                    sheet = workbook.Worksheets[0];
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    // Create a new workbook with sample data and a chart
                    workbook = new Workbook();
                    sheet = workbook.Worksheets[0];

                    // Populate sample data
                    sheet.Cells["A1"].PutValue("Category");
                    sheet.Cells["B1"].PutValue("Value");
                    sheet.Cells["A2"].PutValue("Product A");
                    sheet.Cells["B2"].PutValue(120);
                    sheet.Cells["A3"].PutValue("Product B");
                    sheet.Cells["B3"].PutValue(85);
                    sheet.Cells["A4"].PutValue("Product C");
                    sheet.Cells["B4"].PutValue(150);

                    // Add a column chart
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                    Chart chart = sheet.Charts[chartIndex];
                    chart.NSeries.Add("B2:B4", true);
                    chart.NSeries.CategoryData = "A2:A4";
                    chart.Title.Text = "Sales Overview";

                    Console.WriteLine("Created a new workbook with sample data and a chart.");
                }

                // Ensure there is at least one chart to export
                if (sheet.Charts.Count == 0)
                {
                    int chartIdx = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 10);
                    Chart defaultChart = sheet.Charts[chartIdx];
                    defaultChart.NSeries.Add("B2:B4", true);
                    defaultChart.NSeries.CategoryData = "A2:A4";
                    defaultChart.Title.Text = "Default Chart";

                    Console.WriteLine("No chart found in the worksheet. Added a default chart.");
                }

                // Use the first chart for export
                Chart exportChart = sheet.Charts[0];

                // Configure image options for high‑definition PNG (300 DPI)
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Define output file path
                string outputPath = "output_chart.png";

                // Export the chart as PNG with the specified DPI
                exportChart.ToImage(outputPath, imgOptions);

                Console.WriteLine($"Chart successfully saved to \"{outputPath}\" with 300 DPI resolution.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the chart image:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}