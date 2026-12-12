// Title: Export an Excel chart to SVG with Aspose.Cells for .NET (C#) to retain vector scalability
// Common Searches: C# Aspose.Cells export chart to SVG with vector output | How to save an Excel chart as scalable SVG using Aspose.Cells in .NET | Set CSS class prefix and fit‑to‑viewport when exporting chart to SVG with Aspose.Cells | ImageOrPrintOptions SVG settings for chart rendering in Aspose.Cells C# | Export a column chart from a workbook to an SVG file using Aspose.Cells
// Tags: Aspose.Cells chart ToImage SVG export | ImageOrPrintOptions ImageType Svg configuration | SvgCssPrefix property Aspose.Cells | SVGFitToViewPort option Aspose.Cells | C# export Excel chart as vector graphics

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsChartToSvgDemo
{
    // The example loads or creates a workbook, obtains (or adds) a chart, configures ImageOrPrintOptions with ImageType.Svg, SvgCssPrefix, and SVGFitToViewPort, and then uses chart.ToImage to export the chart as an SVG file, preserving vector quality for scalable web graphics.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Load or create a workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                string inputPath = args.Length > 0 ? args[0] : string.Empty;

                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a sample workbook in memory...");
                    workbook = CreateSampleWorkbook();
                }

                // -----------------------------------------------------------------
                // 2. Retrieve the first worksheet and add a chart (if not already present)
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];

                Chart chart;
                if (sheet.Charts.Count > 0)
                {
                    chart = sheet.Charts[0];
                    Console.WriteLine("Using the first existing chart in the worksheet.");
                }
                else
                {
                    Console.WriteLine("Adding a new column chart to the worksheet...");
                    int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                    chart = sheet.Charts[chartIndex];

                    // Define the data range for the chart.
                    chart.SetChartDataRange("A1:B5", true);
                    chart.Title.Text = "Sample Sales Chart";
                }

                // -----------------------------------------------------------------
                // 3. Configure SVG export options
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Svg,      // Request SVG output
                    OnePagePerSheet = true,         // Render the whole sheet as a single page
                    // The following properties are the supported way to set SVG options
                    SvgCssPrefix = "myChart_",      // Prefix for generated CSS class names
                    SVGFitToViewPort = true         // Make the SVG fit the viewport (responsive)
                };

                // -----------------------------------------------------------------
                // 4. Export the chart to an SVG file
                // -----------------------------------------------------------------
                string outputDir = Path.Combine(Environment.CurrentDirectory, "Output");
                Directory.CreateDirectory(outputDir);
                string svgPath = Path.Combine(outputDir, "ChartExport.svg");

                try
                {
                    Console.WriteLine($"Exporting chart to SVG file \"{svgPath}\"...");
                    chart.ToImage(svgPath, imgOptions);
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to export chart to SVG: {ex.Message}");
                }

                // Verify that the file was created and has content.
                if (File.Exists(svgPath) && new FileInfo(svgPath).Length > 0)
                {
                    Console.WriteLine("SVG export succeeded.");
                }
                else
                {
                    Console.WriteLine("SVG export failed: file was not created or is empty.");
                }

                // -----------------------------------------------------------------
                // 5. (Optional) Save the workbook for reference
                // -----------------------------------------------------------------
                string workbookPath = Path.Combine(outputDir, "WorkbookWithChart.xlsx");
                workbook.Save(workbookPath);
                Console.WriteLine($"Workbook saved to \"{workbookPath}\" for reference.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A Workbook instance populated with sample data.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header row
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Units Sold");

            // Sample data rows
            ws.Cells["A2"].PutValue("Apples");
            ws.Cells["B2"].PutValue(150);
            ws.Cells["A3"].PutValue("Bananas");
            ws.Cells["B3"].PutValue(200);
            ws.Cells["A4"].PutValue("Cherries");
            ws.Cells["B4"].PutValue(120);
            ws.Cells["A5"].PutValue("Dates");
            ws.Cells["B5"].PutValue(80);

            // Adjust column widths for better appearance
            ws.Cells.SetColumnWidth(0, 15);
            ws.Cells.SetColumnWidth(1, 12);

            return wb;
        }
    }
}
