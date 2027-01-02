using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Charts;

class Program
{
    static void Main()
    {
        // ------------------------------------------------------------
        // 1. Prepare a workbook with sample data and a chart
        // ------------------------------------------------------------
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];

        // Populate sample data
        sheet.Cells["A1"].PutValue("Category");
        sheet.Cells["B1"].PutValue("Value");
        sheet.Cells["A2"].PutValue("Apple");
        sheet.Cells["B2"].PutValue(30);
        sheet.Cells["A3"].PutValue("Banana");
        sheet.Cells["B3"].PutValue(45);
        sheet.Cells["A4"].PutValue("Cherry");
        sheet.Cells["B4"].PutValue(25);

        // Add a column chart that uses the data above
        int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
        Chart chart = sheet.Charts[chartIndex];
        chart.NSeries.Add("B2:B4", true);
        chart.NSeries.CategoryData = "A2:A4";
        chart.Title.Text = "Fruit Sales";

        // ------------------------------------------------------------
        // 2. Configure SVG rendering options
        // ------------------------------------------------------------
        // ImageOrPrintOptions is the classic way to render a chart.
        // We set the image type to SVG and enable FitToViewPort so that
        // the generated SVG contains a viewBox attribute, allowing
        // responsive scaling in modern browsers.
        ImageOrPrintOptions options = new ImageOrPrintOptions
        {
            ImageType = Aspose.Cells.Drawing.ImageType.Svg,
            OnePagePerSheet = true,
            // The property is marked obsolete but still functional.
            // It forces the SVG to include a viewBox attribute.
            SVGFitToViewPort = true,

            // Optional: add a CSS prefix to avoid style collisions.
            SvgCssPrefix = "mychart_"
        };

        // ------------------------------------------------------------
        // 3. Render the chart to an SVG file
        // ------------------------------------------------------------
        string outputSvgPath = "ChartOutput.svg";

        // Use the Chart object's ToImage method which respects the
        // ImageOrPrintOptions we configured.
        chart.ToImage(outputSvgPath, options);

        Console.WriteLine($"Chart exported to SVG: {Path.GetFullPath(outputSvgPath)}");

        // ------------------------------------------------------------
        // 4. Verify that the SVG contains a viewBox attribute
        // ------------------------------------------------------------
        string svgContent = File.ReadAllText(outputSvgPath);
        bool hasViewBox = svgContent.Contains("viewBox");
        Console.WriteLine($"SVG contains viewBox attribute: {hasViewBox}");

        // Show a short snippet of the SVG header for confirmation
        int headerEnd = svgContent.IndexOf('>') + 1;
        Console.WriteLine("SVG header snippet:");
        Console.WriteLine(svgContent.Substring(0, Math.Min(headerEnd + 200, svgContent.Length)));
    }
}