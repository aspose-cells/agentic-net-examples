// Title: Rotate an Aspose.Cells‑generated SVG chart by 45° using a CSS transform in C#
// Common Searches: C# add CSS rotate(45deg) to SVG chart exported from Aspose.Cells | how to inject a style attribute into Aspose.Cells chart SVG file | apply transform-origin center to Aspose.Cells SVG output in .NET | modify root <svg> tag after chart.ToImage with Aspose.Cells | rotate Aspose.Cells column chart SVG using CSS in C# program | Aspose.Cells render chart to SVG then apply CSS rotation
// Tags: Aspose.Cells SVG chart CSS transform | C# add style attribute to generated SVG | rotate SVG root element 45deg | modify Aspose.Cells chart SVG output | apply transform-origin center to SVG

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;

namespace AsposeCellsSvgRotateDemo
{
    // The example creates a workbook, adds a column chart, exports the chart to SVG with Aspose.Cells, reads the SVG file, injects a CSS style containing a 45‑degree rotate transform and a centered transform‑origin into the root <svg> tag (appending or creating a style attribute as needed), and saves the modified SVG back to disk.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust if you run the program from a different folder
            string outputSvgPath = "ChartRotated.svg";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook with sample data and a chart
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample data
                sheet.Cells["A1"].PutValue("Month");
                sheet.Cells["B1"].PutValue("Revenue");
                sheet.Cells["A2"].PutValue("Jan");
                sheet.Cells["A3"].PutValue("Feb");
                sheet.Cells["A4"].PutValue("Mar");
                sheet.Cells["B2"].PutValue(1200);
                sheet.Cells["B3"].PutValue(1500);
                sheet.Cells["B4"].PutValue(1800);

                // Add a column chart
                int chartIdx = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 10);
                Chart chart = sheet.Charts[chartIdx];
                chart.SetChartDataRange("A1:B4", true);
                chart.Title.Text = "Quarterly Revenue";

                // ------------------------------------------------------------
                // 2. Render the chart to SVG using SvgImageOptions
                // ------------------------------------------------------------
                SvgImageOptions svgOptions = new SvgImageOptions
                {
                    // Optional: give a CSS prefix so we can target the chart via CSS if needed
                    CssPrefix = "mychart-"
                };

                // Save the chart as SVG
                chart.ToImage(outputSvgPath, svgOptions);
                Console.WriteLine($"Chart saved as SVG to '{outputSvgPath}'.");

                // ------------------------------------------------------------
                // 3. Inject a CSS rotate transform (45 degrees) into the SVG
                // ------------------------------------------------------------
                string svgContent = File.ReadAllText(outputSvgPath, Encoding.UTF8);

                // Build a simple style block that rotates the whole SVG.
                // We apply the transform to the root <svg> element via a style attribute.
                // If the <svg> tag already contains a style attribute we append to it.
                const string rotateStyle = "transform:rotate(45deg);transform-origin:center;";

                // Find the opening <svg ...> tag
                int svgTagStart = svgContent.IndexOf("<svg", StringComparison.OrdinalIgnoreCase);
                if (svgTagStart == -1)
                {
                    throw new InvalidOperationException("The generated file does not contain an <svg> element.");
                }

                int svgTagEnd = svgContent.IndexOf('>', svgTagStart);
                if (svgTagEnd == -1)
                {
                    throw new InvalidOperationException("Malformed SVG: cannot locate the end of the <svg> tag.");
                }

                // Extract the tag content
                string svgTag = svgContent.Substring(svgTagStart, svgTagEnd - svgTagStart + 1);

                // Determine whether a style attribute already exists
                string modifiedSvgTag;
                if (svgTag.IndexOf("style=", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    // Append our rotate style to the existing style attribute
                    int styleAttrStart = svgTag.IndexOf("style=", StringComparison.OrdinalIgnoreCase);
                    int quoteStart = svgTag.IndexOf('"', styleAttrStart);
                    int quoteEnd = svgTag.IndexOf('"', quoteStart + 1);
                    if (quoteStart == -1 || quoteEnd == -1)
                        throw new InvalidOperationException("Unable to parse existing style attribute.");

                    string existingStyle = svgTag.Substring(quoteStart + 1, quoteEnd - quoteStart - 1);
                    string newStyle = existingStyle.TrimEnd(' ', ';') + "; " + rotateStyle + "\"";
                    modifiedSvgTag = svgTag.Substring(0, quoteStart + 1) + newStyle + svgTag.Substring(quoteEnd);
                }
                else
                {
                    // Insert a new style attribute before the closing '>'
                    modifiedSvgTag = svgTag.Insert(svgTag.Length - 1, $" style=\"{rotateStyle}\"");
                }

                // Replace the original <svg> tag with the modified one
                svgContent = svgContent.Remove(svgTagStart, svgTag.Length);
                svgContent = svgContent.Insert(svgTagStart, modifiedSvgTag);

                // ------------------------------------------------------------
                // 4. Write the modified SVG back to disk
                // ------------------------------------------------------------
                File.WriteAllText(outputSvgPath, svgContent, Encoding.UTF8);
                Console.WriteLine("CSS rotate transform (45°) applied to the SVG chart element successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the SVG chart:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
