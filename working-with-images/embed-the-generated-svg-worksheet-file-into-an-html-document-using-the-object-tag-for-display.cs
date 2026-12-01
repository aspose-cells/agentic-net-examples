// Title: Generate an SVG of an Excel worksheet with Aspose.Cells and embed it in an HTML page using the <object> tag (C#)
// Common Searches: C# Aspose.Cells render worksheet to SVG and embed in HTML with object tag | how to use SheetRender to create SVG from an Excel workbook in .NET | display Aspose.Cells generated SVG in a web browser using <object> | Aspose.Cells ImageOrPrintOptions SVG output example C# | embed generated worksheet.svg into an HTML page programmatically
// Tags: Aspose.Cells SheetRender SVG generation | C# render Excel to SVG | embed SVG in HTML using object element | ImageOrPrintOptions SVG rendering Aspose.Cells | display Excel worksheet as scalable vector graphics

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SvgEmbedExample
{
    // The example creates a Workbook, fills it with sample data, calculates formulas, and uses Aspose.Cells SheetRender with ImageOrPrintOptions (ImageType.Svg, OnePagePerSheet) to produce a worksheet SVG file. It then generates an HTML document that embeds the SVG via an <object> tag, writes both files to the current directory, and instructs the user to open the HTML file in a browser to view the embedded worksheet.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output folder (current directory)
            string outputFolder = Directory.GetCurrentDirectory();

            // File names
            string svgFileName = "worksheet.svg";
            string htmlFileName = "embed_svg.html";

            // Full paths
            string svgPath = Path.Combine(outputFolder, svgFileName);
            string htmlPath = Path.Combine(outputFolder, htmlFileName);

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some cells
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["C1"].PutValue("Price");

                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["C2"].PutValue(0.5);

                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(7);
                sheet.Cells["C3"].PutValue(0.3);

                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
                sheet.Cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

                // Calculate formulas so that values are available in the SVG
                workbook.CalculateFormula();

                // -------------------------------------------------
                // 2. Render the worksheet to an SVG file
                // -------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                    OnePagePerSheet = true
                };

                // Use SheetRender to generate the SVG
                SheetRender renderer = new SheetRender(sheet, options);
                // Render the first (and only) page to the SVG file
                renderer.ToImage(0, svgPath);

                Console.WriteLine($"SVG file generated at: {svgPath}");

                // -------------------------------------------------
                // 3. Create an HTML document that embeds the SVG using <object>
                // -------------------------------------------------
                string htmlContent = $@"<!DOCTYPE html>
<html>
<head>
    <meta charset=""UTF-8"">
    <title>Embedded SVG Worksheet</title>
    <style>
        body, html {{ margin:0; padding:0; height:100%; }}
        object {{ width:100%; height:100%; border:none; }}
    </style>
</head>
<body>
    <object data=""{svgFileName}"" type=""image/svg+xml""></object>
</body>
</html>";

                File.WriteAllText(htmlPath, htmlContent);
                Console.WriteLine($"HTML file generated at: {htmlPath}");

                // -------------------------------------------------
                // 4. Inform the user how to view the result
                // -------------------------------------------------
                Console.WriteLine("Open the generated HTML file in a web browser to view the embedded SVG worksheet.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the SVG or HTML:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
