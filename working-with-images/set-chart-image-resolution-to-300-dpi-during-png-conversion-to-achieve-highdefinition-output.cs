// Title: Export an Aspose.Cells chart to a high‑resolution 300 DPI PNG image in C#
// Common Searches: C# Aspose.Cells export chart as PNG with 300 DPI | how to set ImageOrPrintOptions DPI for chart rendering in Aspose.Cells | generate high‑definition PNG from Excel chart using Aspose.Cells .NET | Aspose.Cells chart ToImage method DPI configuration example | set horizontal and vertical resolution for chart image in Aspose.Cells C#
// Tags: chart export to PNG with custom DPI Aspose.Cells | ImageOrPrintOptions DPI configuration for chart rendering | high‑resolution chart image generation C# | Aspose.Cells 300 DPI PNG output | C# Excel chart to high‑definition PNG

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsChartDpiDemo
{
    // The sample creates a workbook, adds sample data and a column chart, configures ImageOrPrintOptions with 300 DPI horizontal and vertical resolution for PNG output, and uses Chart.ToImage to save a high‑definition PNG file named "Chart_300dpi.png".
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and obtain the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate the worksheet with sample data for the chart.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Product A");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Product B");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Product C");
                sheet.Cells["B4"].PutValue(150);
                sheet.Cells["A5"].PutValue("Product D");
                sheet.Cells["B5"].PutValue(60);

                // -----------------------------------------------------------------
                // 3. Add a column chart to the worksheet.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 7, 0, 20, 10);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart.
                chart.NSeries.Add("B2:B5", true);          // Values
                chart.NSeries.CategoryData = "A2:A5";      // Categories
                chart.Title.Text = "Sales by Product";

                // -----------------------------------------------------------------
                // 4. Configure image rendering options for high‑definition PNG.
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,   // Output format
                    HorizontalResolution = 300, // 300 DPI horizontally
                    VerticalResolution = 300    // 300 DPI vertically
                };

                // -----------------------------------------------------------------
                // 5. Render the chart to a PNG file using the specified DPI.
                // -----------------------------------------------------------------
                string outputFile = "Chart_300dpi.png";
                chart.ToImage(outputFile, imgOptions);

                Console.WriteLine($"Chart successfully saved to \"{outputFile}\" with 300 DPI resolution.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here – no failures are hidden.
                Console.Error.WriteLine("An error occurred while generating the chart image:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
