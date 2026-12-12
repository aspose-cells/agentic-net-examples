// Title: Export an Excel column chart to selectable SVG using Aspose.Cells for .NET (C#)
// Common Searches: how to export an Excel chart as SVG with selectable text using Aspose.Cells C# | Aspose.Cells C# generate SVG from a column chart preserving text selection | C# export chart to scalable SVG file with Aspose.Cells ImageOrPrintOptions | convert Excel column chart to SVG while keeping text selectable in the browser | Aspose.Cells export chart to SVG OnePagePerSheet setting example
// Tags: Aspose.Cells chart SVG conversion | C# ImageOrPrintOptions SVG export | column chart SVG generation Aspose | preserve selectable text in SVG chart | OnePagePerSheet SVG setting Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

// The sample creates a workbook, fills it with sample data, adds a column chart, configures ImageOrPrintOptions for SVG output (ImageType.Svg, OnePagePerSheet, SVGFitToViewPort), and uses chart.ToImage to export the chart as an SVG file where all chart text is rendered as selectable <text> elements.
class Program
{
    static void Main()
    {
        // Output SVG file path
        string outputSvgPath = "ChartOutput.svg";

        // -----------------------------------------------------------------
        // 1. Create a workbook and fill it with sample data for the chart
        // -----------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["B1"].PutValue("Value");

        sheet.Cells["A2"].PutValue("Apple");
        sheet.Cells["B2"].PutValue(120);

        sheet.Cells["A3"].PutValue("Orange");
        sheet.Cells["B3"].PutValue(80);

        sheet.Cells["A4"].PutValue("Banana");
        sheet.Cells["B4"].PutValue(150);

        // -----------------------------------------------------------------
        // 2. Add a column chart that uses the data above
        // -----------------------------------------------------------------
        int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
        Chart chart = sheet.Charts[chartIndex];

        // Define the series (values) and the category (labels)
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";

        // Optional: give the chart a title
        chart.Title.Text = "Fruit Sales";

        // -----------------------------------------------------------------
        // 3. Configure SVG export options
        // -----------------------------------------------------------------
        ImageOrPrintOptions svgOptions = new ImageOrPrintOptions
        {
            ImageType = ImageType.Svg,          // Export as SVG
            OnePagePerSheet = true,             // One SVG per sheet/page
            SVGFitToViewPort = true             // Make the SVG fit the viewport (optional)
            // Text in the chart is rendered as <text> elements by default,
            // which keeps it selectable in browsers. No extra flag is required.
        };

        // -----------------------------------------------------------------
        // 4. Export the chart to an SVG file
        // -----------------------------------------------------------------
        try
        {
            // The overload that accepts a file name and ImageOrPrintOptions
            chart.ToImage(outputSvgPath, svgOptions);
            Console.WriteLine($"Chart successfully exported to SVG: {Path.GetFullPath(outputSvgPath)}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error exporting chart to SVG: {ex.Message}");
        }
    }
}
