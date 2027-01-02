using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SvgMinifier
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: SvgMinifier.exe [input.xlsx] [output.svg]
        /// If no arguments are supplied a sample workbook is created in memory.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : null;
            string outputPath = args.Length > 1 ? args[1] : "minified_output.svg";

            // Load or create a workbook
            Workbook workbook = LoadOrCreateWorkbook(inputPath);

            // Render the first worksheet to SVG using SheetRender
            string rawSvg = RenderWorksheetToSvg(workbook.Worksheets[0]);

            // Minify the SVG content (remove comments and unnecessary whitespace)
            string minifiedSvg = MinifySvg(rawSvg);

            // Write the minified SVG to the output file
            File.WriteAllText(outputPath, minifiedSvg, Encoding.UTF8);
            Console.WriteLine($"Minified SVG saved to: {Path.GetFullPath(outputPath)}");
        }

        /// <summary>
        /// Loads a workbook from the specified path or creates a sample workbook if the path is null or invalid.
        /// </summary>
        private static Workbook LoadOrCreateWorkbook(string path)
        {
            if (!string.IsNullOrEmpty(path) && File.Exists(path))
            {
                try
                {
                    return new Workbook(path);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook from '{path}'. Creating a sample workbook instead. Error: {ex.Message}");
                }
            }

            // Create a sample workbook with some data and basic formatting
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "SampleData";

            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");

            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["C2"].PutValue(0.5);

            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(80);
            ws.Cells["C3"].PutValue(0.3);

            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(150);
            ws.Cells["C4"].PutValue(0.8);

            // Add a simple formula
            ws.Cells["D1"].PutValue("Total");
            ws.Cells["D2"].Formula = "=B2*C2";
            ws.Cells["D3"].Formula = "=B3*C3";
            ws.Cells["D4"].Formula = "=B4*C4";

            // Calculate formulas so that values are present in the SVG
            wb.CalculateFormula();

            return wb;
        }

        /// <summary>
        /// Renders a worksheet to an SVG string using SheetRender.
        /// </summary>
        private static string RenderWorksheetToSvg(Worksheet worksheet)
        {
            // Configure rendering options for SVG output
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Svg,
                OnePagePerSheet = true,
                // Optional: set a CSS prefix to avoid class name collisions (not required for minification)
                // SvgCssPrefix = "asp_"
            };

            // Use SheetRender to render the first (and only) page to a memory stream
            using (MemoryStream svgStream = new MemoryStream())
            {
                SheetRender renderer = new SheetRender(worksheet, options);
                // Render page 0 (zero‑based index) to the stream
                renderer.ToImage(0, svgStream);
                renderer.Dispose();

                // Reset stream position and read the SVG content as text
                svgStream.Position = 0;
                using (StreamReader reader = new StreamReader(svgStream, Encoding.UTF8))
                {
                    return reader.ReadToEnd();
                }
            }
        }

        /// <summary>
        /// Minifies SVG content by:
        /// 1. Removing XML comments (<!-- ... -->)
        /// 2. Collapsing multiple whitespace characters into a single space
        /// 3. Removing whitespace between tags (e.g., >   < becomes ><)
        /// </summary>
        private static string MinifySvg(string svg)
        {
            if (string.IsNullOrEmpty(svg))
                return svg;

            // Remove XML comments
            string withoutComments = Regex.Replace(svg, @"<!--.*?-->", string.Empty, RegexOptions.Singleline);

            // Collapse whitespace between tags and within attribute values where safe
            // First, remove line breaks and tabs
            string noLineBreaks = Regex.Replace(withoutComments, @"[\r\n\t]+", " ");

            // Then collapse multiple spaces into a single space
            string collapsedSpaces = Regex.Replace(noLineBreaks, @" {2,}", " ");

            // Finally, remove spaces between '>' and '<' to tighten the markup
            string minified = Regex.Replace(collapsedSpaces, @">\s+<", "><");

            // Trim leading/trailing whitespace
            return minified.Trim();
        }
    }
}