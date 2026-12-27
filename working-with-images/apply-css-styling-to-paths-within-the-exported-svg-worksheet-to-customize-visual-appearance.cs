using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgCssDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the intermediate and final SVG files
            const string originalSvgPath = "worksheet_original.svg";
            const string styledSvgPath = "worksheet_styled.svg";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Fill some cells – the data will be rendered as text paths in SVG
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Revenue");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["B3"].PutValue(1500);
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B4"].PutValue(1800);

                // Add a simple line chart to generate more SVG path elements
                int chartIdx = sheet.Charts.Add(ChartType.Line, 6, 0, 20, 10);
                Chart chart = sheet.Charts[chartIdx];
                chart.SetChartDataRange("A1:B4", true);

                // ------------------------------------------------------------
                // 2. Configure SVG export options with a CSS prefix.
                // ------------------------------------------------------------
                SvgImageOptions svgOptions = new SvgImageOptions
                {
                    // The prefix will be added before every generated CSS class name.
                    CssPrefix = "myPrefix-"
                };

                // ------------------------------------------------------------
                // 3. Export the worksheet to an SVG file using SheetRender.
                // ------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, svgOptions);
                renderer.ToImage(0, originalSvgPath);
                Console.WriteLine($"Worksheet exported to SVG: {originalSvgPath}");

                // ------------------------------------------------------------
                // 4. Read the generated SVG, inject custom CSS, and save.
                // ------------------------------------------------------------
                if (!File.Exists(originalSvgPath))
                {
                    Console.WriteLine($"Error: SVG file '{originalSvgPath}' was not created.");
                    return;
                }

                string svgContent;
                try
                {
                    svgContent = File.ReadAllText(originalSvgPath);
                }
                catch (Exception readEx)
                {
                    Console.WriteLine("Failed to read the generated SVG:");
                    Console.WriteLine(readEx.Message);
                    return;
                }

                // Prepare a CSS block that targets the prefixed classes.
                string customCss = @"
    <style type=""text/css"">
        /* Example: make all generated paths red with a thicker stroke */
        .myPrefix-c0, .myPrefix-c1, .myPrefix-c2, .myPrefix-c3,
        .myPrefix-c4, .myPrefix-c5, .myPrefix-c6, .myPrefix-c7,
        .myPrefix-c8, .myPrefix-c9 {
            stroke: #FF0000;
            stroke-width: 2;
            fill: none;
        }
    </style>";

                // Insert the CSS block right after the opening <svg> tag.
                int insertPos = svgContent.IndexOf('>') + 1; // position after first '>'
                if (insertPos > 0 && insertPos < svgContent.Length)
                {
                    svgContent = svgContent.Insert(insertPos, customCss);
                }
                else
                {
                    Console.WriteLine("Warning: Unable to locate <svg> tag for CSS injection.");
                }

                // Save the modified SVG.
                try
                {
                    File.WriteAllText(styledSvgPath, svgContent);
                    Console.WriteLine($"Styled SVG saved as: {styledSvgPath}");
                }
                catch (Exception writeEx)
                {
                    Console.WriteLine("Failed to write the styled SVG:");
                    Console.WriteLine(writeEx.Message);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}