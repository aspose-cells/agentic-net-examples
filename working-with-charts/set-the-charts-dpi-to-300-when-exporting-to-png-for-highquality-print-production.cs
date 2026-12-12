// Title: Export a column chart to a 300 DPI PNG file with Aspose.Cells for C#
// Common Searches: Aspose.Cells C# set chart export DPI to 300 for PNG | How to export a chart as high‑resolution PNG using ImageOrPrintOptions in C# | C# Aspose.Cells chart ToImage with 300 DPI horizontal and vertical resolution | Generate print‑ready PNG chart at 300 DPI with Aspose.Cells library | Set ImageOrPrintOptions resolution for chart export in Aspose.Cells C#
// Tags: Aspose.Cells chart PNG export DPI | ImageOrPrintOptions resolution settings C# | high‑resolution chart export Aspose.Cells | column chart ToImage 300 DPI | print‑ready PNG chart Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsChartDpiExport
{
    // The example creates a workbook, adds sample data and a column chart, configures ImageOrPrintOptions with ImageType.Png and both HorizontalResolution and VerticalResolution set to 300 DPI, and then uses chart.ToImage to export the chart as a high‑quality 300 DPI PNG suitable for print production.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output PNG file
                string outputPath = "Chart_300dpi.png";

                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Product A");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Product B");
                sheet.Cells["B3"].PutValue(250);
                sheet.Cells["A4"].PutValue("Product C");
                sheet.Cells["B4"].PutValue(180);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";
                chart.Title.Text = "Sales by Product";

                // Configure image export options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,          // Export as PNG
                    HorizontalResolution = 300,         // Set horizontal DPI
                    VerticalResolution = 300,           // Set vertical DPI
                    // Optional: ensure the chart fits the image size
                    // SetDesiredSize can be used if a specific pixel size is required
                };

                // Export the chart to a PNG file with the specified DPI
                chart.ToImage(outputPath, imgOptions);

                Console.WriteLine($"Chart successfully exported to \"{outputPath}\" with 300 DPI.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the chart:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
