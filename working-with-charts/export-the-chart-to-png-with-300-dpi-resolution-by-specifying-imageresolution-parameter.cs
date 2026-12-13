// Title: Export a column chart to a 300 DPI PNG file using Aspose.Cells ImageOrPrintOptions in C#
// Common Searches: Aspose.Cells C# export chart as PNG with 300 DPI resolution | How to set horizontal and vertical resolution for chart image in Aspose.Cells | C# Aspose.Cells ImageOrPrintOptions PNG high resolution chart export | Saving Aspose.Cells chart to PNG at 300 DPI using ToImage method | Configure ImageOrPrintOptions for 300 DPI PNG output in Aspose.Cells C#
// Tags: chart export png 300dpi Aspose.Cells | ImageOrPrintOptions resolution C# | Aspose.Cells ToImage high resolution | column chart PNG export Aspose.Cells | set chart image DPI Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;   // Required for ImageType enum

namespace ExportChartToPng
{
    // The example creates a workbook, adds sample fruit data, builds a column chart, configures ImageOrPrintOptions with PNG format and 300 DPI horizontal and vertical resolution, and exports the chart to a PNG file named 'chart_300dpi.png' using the ToImage method.
    class Program
    {
        static void Main(string[] args)
        {
            // Output file path
            string outputPath = "chart_300dpi.png";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(50);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(30);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(20);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = sheet.Charts[chartIndex];
                chart.Title.Text = "Fruit Sales";
                chart.NSeries.Add("B2:B4", true);          // Values
                chart.NSeries.CategoryData = "A2:A4";      // Categories

                // Set image options: PNG format with 300 DPI resolution
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,          // Use Aspose.Cells.Drawing.ImageType
                    HorizontalResolution = 300,         // 300 DPI horizontally
                    VerticalResolution = 300            // 300 DPI vertically
                };

                // Export the chart to a PNG file using the specified options
                chart.ToImage(outputPath, options);
                Console.WriteLine($"Chart successfully exported to '{outputPath}' at 300 DPI.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to export chart: " + ex.Message);
            }
        }
    }
}
