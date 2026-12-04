// Title: Export a column chart as an SVG vector graphic with Aspose.Cells in C#
// Common Searches: C# Aspose.Cells export chart to SVG file | How to save an Excel column chart as SVG using Aspose.Cells | Aspose.Cells ImageOrPrintOptions for SVG chart output in .NET | Generate scalable SVG from Excel chart with Aspose.Cells example | Export Aspose.Cells chart to vector graphic for web embedding | Set OnePagePerSheet true to render full chart to SVG in Aspose.Cells
// Tags: Aspose.Cells SVG chart generation C# | ImageOrPrintOptions ImageType.Svg configuration | OnePagePerSheet option for full chart SVG | column chart vector export Aspose.Cells | scalable SVG output from Excel chart .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;      // Needed for ImageType enum
using Aspose.Cells.Rendering;

namespace AsposeCellsChartToSvg
{
    // The sample creates a workbook, adds sample data and a column chart, configures ImageOrPrintOptions with ImageType.Svg and OnePagePerSheet=true, and calls chart.ToImage to export the chart as an SVG vector file.
    class Program
    {
        static void Main()
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Header
                sheet.Cells["A1"].PutValue("Category");
                sheet.Cells["B1"].PutValue("Value");

                // Data rows
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(80);
                sheet.Cells["A4"].PutValue("Banana");
                sheet.Cells["B4"].PutValue(150);

                // -----------------------------------------------------------------
                // 2. Add a column chart that uses the data above.
                // -----------------------------------------------------------------
                int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = sheet.Charts[chartIndex];

                // Define the series (values) and the category (X‑axis) data.
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Optional: give the chart a title.
                chart.Title.Text = "Fruit Sales";

                // -----------------------------------------------------------------
                // 3. Configure ImageOrPrintOptions for SVG output.
                // -----------------------------------------------------------------
                ImageOrPrintOptions svgOptions = new ImageOrPrintOptions
                {
                    // The ImageType tells Aspose.Cells to generate SVG.
                    ImageType = ImageType.Svg,

                    // OnePagePerSheet ensures the whole chart is rendered to a single SVG.
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 4. Export the chart to an SVG file.
                // -----------------------------------------------------------------
                string outputFile = Path.Combine(Directory.GetCurrentDirectory(), "ChartExport.svg");
                chart.ToImage(outputFile, svgOptions);

                Console.WriteLine($"Chart successfully exported to SVG: {outputFile}");
            }
            catch (Exception ex)
            {
                // Any exception (e.g., missing license, file I/O) will be reported here.
                Console.Error.WriteLine($"Error during SVG export: {ex.Message}");
            }
        }
    }
}
