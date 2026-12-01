// Title: Generate a fixed-size SVG from an Aspose.Cells worksheet without a viewBox using C#
// Common Searches: C# Aspose.Cells export worksheet to SVG without viewBox attribute | How to disable viewBox in SVG output with Aspose.Cells ImageOrPrintOptions | Create fixed-size SVG from Excel sheet using Aspose.Cells C# example | Aspose.Cells SVGFitToViewPort false to remove viewBox from generated SVG | Render Excel worksheet as SVG without viewBox using SheetRender C#
// Tags: Aspose.Cells worksheet to SVG conversion | remove viewBox attribute in Aspose.Cells SVG output | SVGFitToViewPort false setting | fixed-size SVG generation from Excel | C# SheetRender SVG export configuration

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a workbook, fills a worksheet with data, configures ImageOrPrintOptions to produce SVG output with OnePagePerSheet enabled and SVGFitToViewPort set to false, renders the first worksheet to an SVG file using SheetRender, and verifies that the resulting SVG does not contain a viewBox attribute, yielding a fixed-size vector image.
class Program
{
    static void Main()
    {
        try
        {
            // Path for the generated SVG file
            const string outputSvgPath = "output.svg";

            // Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "SampleSheet";

            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Quantity");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(85);
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(45);

            // Configure image options for SVG output
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                // Specify that we want SVG output
                ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                // Render the whole sheet on a single page
                OnePagePerSheet = true,
                // Disable viewBox generation for fixed‑size SVG
                SVGFitToViewPort = false // Obsolete but still functional in current API
            };

            // Render the worksheet to SVG
            SheetRender renderer = new SheetRender(sheet, imgOptions);
            renderer.ToImage(0, outputSvgPath);

            // Verify that the generated SVG does not contain a viewBox attribute
            if (File.Exists(outputSvgPath))
            {
                string svgContent = File.ReadAllText(outputSvgPath);
                bool containsViewBox = svgContent.Contains("viewBox");
                Console.WriteLine($"SVG generated at: {Path.GetFullPath(outputSvgPath)}");
                Console.WriteLine($"Contains viewBox attribute: {containsViewBox}");
                Console.WriteLine(containsViewBox
                    ? "The viewBox attribute is present – check the SVGFitToViewPort setting."
                    : "Success: viewBox attribute is absent, producing fixed‑size SVG.");
            }
            else
            {
                Console.WriteLine($"Failed to generate SVG file at: {outputSvgPath}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
