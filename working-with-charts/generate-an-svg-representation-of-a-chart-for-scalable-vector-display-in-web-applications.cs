// Title: Generate a Column Chart and Export it as SVG with a Custom CSS Prefix Using Aspose.Cells for C#
// Common Searches: C# Aspose.Cells export column chart to SVG with custom CSS class prefix | How to render an Aspose.Cells chart as scalable SVG in .NET | Saving an Aspose.Cells chart as an SVG file using ImageOrPrintOptions in C# | Apply a CSS prefix to SVG output generated from an Aspose.Cells chart | Create a column chart from worksheet data and convert it to SVG with Aspose.Cells
// Tags: Aspose.Cells chart to SVG conversion | C# column chart SVG export | ImageOrPrintOptions SVG configuration | custom CSS prefix Aspose.Cells SVG | render worksheet chart as scalable vector

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // Needed for ImageType enum

namespace AsposeCellsSvgChartDemo
{
    // The example creates a new Workbook, fills cells A1:B4 with fruit sales data, adds a column chart, and sets a title. It configures ImageOrPrintOptions to use ImageType.Svg, enables one-page rendering, applies a CSS class prefix (myPrefix_), and fits the SVG to the viewport. The chart is then saved as an SVG file via chart.ToImage, and the code verifies the file creation and the presence of the custom CSS prefix.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // -----------------------------------------------------------------
                // 2. Populate sample data for the chart
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(150);

                // -----------------------------------------------------------------
                // 3. Add a column chart to the worksheet
                // -----------------------------------------------------------------
                // Parameters: chart type, upper left row, upper left column, lower right row, lower right column
                int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Set the data range for the chart (including headers)
                chart.SetChartDataRange("A1:B4", true);

                // Optional: give the chart a title
                chart.Title.Text = "Fruit Sales";

                // -----------------------------------------------------------------
                // 4. Configure SVG rendering options
                // -----------------------------------------------------------------
                ImageOrPrintOptions svgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Svg,          // Output format (requires Aspose.Cells.Drawing)
                    OnePagePerSheet = true,             // Render the whole sheet (or chart) on a single page
                    SvgCssPrefix = "myPrefix_",         // Prefix for generated CSS classes (obsolete but still functional)
                    SVGFitToViewPort = true             // Make the SVG fit the viewport (obsolete but still functional)
                };

                // -----------------------------------------------------------------
                // 5. Render the chart to an SVG file
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Environment.CurrentDirectory, "ChartOutput.svg");

                // Ensure the directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save chart as SVG
                chart.ToImage(outputPath, svgOptions);

                // -----------------------------------------------------------------
                // 6. Verify that the file was created and contains the CSS prefix
                // -----------------------------------------------------------------
                if (File.Exists(outputPath))
                {
                    string svgContent = File.ReadAllText(outputPath);
                    bool containsPrefix = svgContent.Contains("myPrefix_");
                    Console.WriteLine($"SVG chart generated successfully at: {outputPath}");
                    Console.WriteLine($"CSS prefix applied: {containsPrefix}");
                }
                else
                {
                    Console.WriteLine("Failed to create the SVG file.");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred while generating the SVG chart:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
