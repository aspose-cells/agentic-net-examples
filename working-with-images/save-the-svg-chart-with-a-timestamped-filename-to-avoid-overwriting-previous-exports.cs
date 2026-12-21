// Title: Save an Aspose.Cells column chart as an SVG file with a timestamped name in C#
// Common Searches: C# Aspose.Cells export chart to SVG with unique filename | How to generate a timestamped SVG file name when saving an Aspose.Cells chart | Prevent overwriting SVG exports from Aspose.Cells chart in .NET | Aspose.Cells chart ToImage SVG options with timestamp in C# | Create column chart and export to SVG using Aspose.Cells without filename collisions
// Tags: Aspose.Cells chart SVG export C# | generate unique SVG filename .NET | SvgImageOptions for chart rendering | column chart to SVG using Aspose.Cells | prevent file overwrite on chart export

using System;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgExport
{
    // The example creates a workbook, adds sample data, builds a column chart, configures SvgImageOptions for SVG output, generates a filename that includes the current date and time down to milliseconds, and saves the chart as an SVG file using chart.ToImage, ensuring each export has a unique timestamped name and avoids overwriting previous files.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data for the chart
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("A");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("B");
                sheet.Cells["B3"].PutValue(20);
                sheet.Cells["A4"].PutValue("C");
                sheet.Cells["B4"].PutValue(30);

                // Add a column chart to the worksheet
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data source for the chart
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Configure SVG rendering options (use SvgImageOptions to avoid obsolete members)
                SvgImageOptions svgOptions = new SvgImageOptions
                {
                    ImageType = ImageType.Svg,   // Specify SVG format
                    FitToViewPort = true        // Fit SVG to viewport
                };

                // Generate a timestamped filename to avoid overwriting previous exports
                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmssfff");
                string outputFileName = $"ChartExport_{timestamp}.svg";

                // Export the chart as an SVG file
                chart.ToImage(outputFileName, svgOptions);

                Console.WriteLine($"Chart successfully exported to SVG: {outputFileName}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during SVG export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
