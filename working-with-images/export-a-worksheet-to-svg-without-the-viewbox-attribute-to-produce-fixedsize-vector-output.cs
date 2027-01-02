using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorksheetToSvgWithoutViewBox
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Populate some data so the SVG is not empty
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(85);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(45);

                // -----------------------------------------------------------------
                // 2. Configure SVG export options
                // -----------------------------------------------------------------
                // ImageOrPrintOptions is the classic way to render a worksheet to an image.
                // The property SVGFitToViewPort (obsolete) controls whether a viewBox attribute
                // is added to the generated SVG. Setting it to false removes the viewBox,
                // resulting in a fixed‑size vector output.
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Svg, // Export as SVG
                    OnePagePerSheet = true,                       // One SVG per sheet
                    SVGFitToViewPort = false                      // **Key** – no viewBox attribute
                };

                // -----------------------------------------------------------------
                // 3. Render the worksheet to SVG
                // -----------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, options);
                string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleOutput.svg");
                renderer.ToImage(0, outputPath);
                Console.WriteLine($"SVG file generated at: {outputPath}");

                // -----------------------------------------------------------------
                // 4. Verify that the viewBox attribute is absent
                // -----------------------------------------------------------------
                string svgContent = File.ReadAllText(outputPath);
                bool containsViewBox = svgContent.Contains("viewBox");
                Console.WriteLine($"Contains viewBox attribute: {containsViewBox}");
                if (containsViewBox)
                {
                    Console.WriteLine("Warning: viewBox attribute was found. The export options may not have been applied correctly.");
                }
                else
                {
                    Console.WriteLine("Success: viewBox attribute is not present. Fixed‑size SVG generated.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during SVG export:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}