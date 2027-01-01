// Title: Convert an Excel worksheet to a scalable SVG file with viewBox using Aspose.Cells for .NET (C#)
// Common Searches: C# how to export an Excel worksheet to SVG with viewBox using Aspose.Cells | Aspose.Cells render worksheet as single-page SVG with FitToViewPort option | Enable viewBox attribute in SVG output when converting Excel to SVG in .NET | Sample code for converting Excel sheet to scalable SVG with Aspose.Cells | Aspose.Cells SvgImageOptions FitToViewPort example for C#
// Tags: SvgImageOptions FitToViewPort property | Aspose.Cells worksheet to SVG conversion | viewBox attribute in Aspose.Cells SVG export | SheetRender ToImage SVG generation | scalable SVG output from Excel using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SvgExportDemo
{
    // The example loads an Excel workbook (or creates one), sets SvgImageOptions.FitToViewPort to true to embed a viewBox attribute, renders the first worksheet as a single-page SVG via SheetRender, saves the file, and verifies that the SVG contains the viewBox for proper scaling.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine the input workbook path.
                // If a path is supplied as a command‑line argument, use it; otherwise create a sample workbook.
                Workbook workbook;
                string inputPath = args.Length > 0 ? args[0] : string.Empty;

                if (!string.IsNullOrEmpty(inputPath) && File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No valid input file provided. Creating a sample workbook in memory.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure SVG rendering options using the non‑obsolete SvgImageOptions.
                SvgImageOptions options = new SvgImageOptions
                {
                    ImageType = ImageType.Svg,   // Output format
                    OnePagePerSheet = true,      // Render the whole sheet as a single SVG page
                    FitToViewPort = true         // Enable viewBox attribute for scalable rendering
                };

                // Render the first worksheet to SVG.
                Worksheet sheet = workbook.Worksheets[0];
                SheetRender renderer = new SheetRender(sheet, options);
                string outputSvgPath = "output.svg";

                Console.WriteLine($"Rendering worksheet \"{sheet.Name}\" to SVG file \"{outputSvgPath}\"...");
                renderer.ToImage(0, outputSvgPath);

                // Verify that the generated SVG contains a viewBox attribute.
                VerifyViewBox(outputSvgPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            // Populate a small table.
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["C2"].PutValue(0.5);

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(85);
            ws.Cells["C3"].PutValue(0.3);

            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(60);
            ws.Cells["C4"].PutValue(1.2);

            // Add a simple formula.
            ws.Cells["D1"].PutValue("Total");
            ws.Cells["D2"].Formula = "=B2*C2";
            ws.Cells["D3"].Formula = "=B3*C3";
            ws.Cells["D4"].Formula = "=B4*C4";

            // Calculate formulas so that values are stored.
            wb.CalculateFormula();

            return wb;
        }

        private static void VerifyViewBox(string svgPath)
        {
            if (!File.Exists(svgPath))
            {
                Console.WriteLine("SVG file was not created.");
                return;
            }

            string svgContent = File.ReadAllText(svgPath);
            bool hasViewBox = svgContent.Contains("viewBox");

            Console.WriteLine($"SVG file \"{svgPath}\" created. viewBox attribute present: {hasViewBox}");
            if (!hasViewBox)
            {
                Console.WriteLine("Warning: viewBox attribute not found. The SVG may not scale as expected.");
            }
        }
    }
}
