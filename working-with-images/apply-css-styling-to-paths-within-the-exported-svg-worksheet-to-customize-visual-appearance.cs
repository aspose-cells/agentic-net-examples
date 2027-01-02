using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgCssStyling
{
    class Program
    {
        /// <summary>
        /// Inserts a CSS block into an SVG document just before the closing </svg> tag.
        /// </summary>
        /// <param name="svgContent">Original SVG markup.</param>
        /// <param name="cssContent">CSS rules to embed.</param>
        /// <returns>Modified SVG markup containing the <style> element.</returns>
        private static string InsertCssIntoSvg(string svgContent, string cssContent)
        {
            const string styleTemplate = "<style type=\"text/css\"><![CDATA[\n{0}\n]]></style>\n";
            string styleBlock = string.Format(styleTemplate, cssContent);

            int insertPos = svgContent.LastIndexOf("</svg>", StringComparison.OrdinalIgnoreCase);
            if (insertPos < 0)
            {
                // If the SVG is malformed, just prepend the style.
                return styleBlock + svgContent;
            }

            return svgContent.Insert(insertPos, styleBlock);
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a sample workbook with some data and a simple chart.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells with sample data.
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Revenue");
                string[] months = { "Jan", "Feb", "Mar", "Apr", "May", "Jun" };
                double[] revenue = { 1200, 1500, 1800, 1600, 2000, 2300 };

                for (int i = 0; i < months.Length; i++)
                {
                    sheet.Cells[i + 1, 0].PutValue(months[i]);      // Column A
                    sheet.Cells[i + 1, 1].PutValue(revenue[i]);    // Column B
                }

                // Add a column chart.
                int chartIdx = sheet.Charts.Add(ChartType.Column, 8, 0, 25, 10);
                Chart chart = sheet.Charts[chartIdx];
                chart.SetChartDataRange("A1:B7", true);
                chart.Title.Text = "Monthly Revenue";

                // ---------------------------------------------------------------
                // 2. Configure SVG export options with a custom CSS prefix.
                // ---------------------------------------------------------------
                SvgImageOptions svgOptions = new SvgImageOptions
                {
                    CssPrefix = "custom-",
                    ImageType = ImageType.Svg,
                    OnePagePerSheet = true
                };

                // ---------------------------------------------------------------
                // 3. Render the worksheet (including the chart) to an SVG string.
                // ---------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, svgOptions);
                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Render the first page (the only page in this simple example).
                    renderer.ToImage(0, svgStream);
                    svgStream.Position = 0;

                    string originalSvg;
                    using (StreamReader reader = new StreamReader(svgStream, Encoding.UTF8))
                    {
                        originalSvg = reader.ReadToEnd();
                    }

                    // -----------------------------------------------------------
                    // 4. Define custom CSS that targets the prefixed SVG elements.
                    // -----------------------------------------------------------
                    string customCss = @"
/* Change the fill colour of the first data series */
.custom-f0 { fill:#ff6666 !important; }

/* Change the stroke colour of the chart axes */
.custom-f1 { stroke:#333333 !important; stroke-width:2px !important; }

/* Make all grid lines semi‑transparent */
.custom-f2 { stroke:rgba(0,0,0,0.2) !important; }

/* Increase the font size of all text elements */
.custom-f3 { font-size:14px !important; }
";

                    // -----------------------------------------------------------
                    // 5. Insert the CSS into the SVG.
                    // -----------------------------------------------------------
                    string styledSvg = InsertCssIntoSvg(originalSvg, customCss);

                    // -----------------------------------------------------------
                    // 6. Save the final SVG to disk.
                    // -----------------------------------------------------------
                    string outputPath = Path.Combine(Environment.CurrentDirectory, "StyledWorksheet.svg");
                    File.WriteAllText(outputPath, styledSvg, Encoding.UTF8);

                    Console.WriteLine($"SVG worksheet saved with custom CSS at: {outputPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the SVG:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}