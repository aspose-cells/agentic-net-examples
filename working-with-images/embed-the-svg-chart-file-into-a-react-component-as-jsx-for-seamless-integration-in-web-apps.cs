using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace SvgToReactComponent
{
    class Program
    {
        /// <summary>
        /// Entry point. Generates an SVG chart from an Excel workbook and embeds it into a React component as JSX.
        /// </summary>
        static void Main(string[] args)
        {
            // Input Excel file (can be changed or passed via args)
            string excelPath = "ChartData.xlsx";
            // Output React component file
            string componentPath = "ChartComponent.jsx";

            try
            {
                // Ensure the Excel file exists
                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file \"{excelPath}\" not found.");
                    return;
                }

                // Load workbook
                Workbook workbook = new Workbook(excelPath);
                Worksheet sheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // OPTIONAL: Create a sample chart if none exists.
                // -------------------------------------------------
                if (sheet.Charts.Count == 0)
                {
                    try
                    {
                        // Add sample data
                        sheet.Cells["A1"].PutValue("Category");
                        sheet.Cells["A2"].PutValue("A");
                        sheet.Cells["A3"].PutValue("B");
                        sheet.Cells["B1"].PutValue("Value");
                        sheet.Cells["B2"].PutValue(10);
                        sheet.Cells["B3"].PutValue(20);

                        // Add a column chart
                        int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                        Chart chart = sheet.Charts[chartIndex];
                        chart.NSeries.Add("B2:B3", true);
                        chart.NSeries.CategoryData = "A2:A3";
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine("Failed to create sample chart: " + ex.Message);
                    }
                }

                // -------------------------------------------------
                // Render the worksheet (first page) to SVG
                // -------------------------------------------------
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Svg,
                    OnePagePerSheet = true,
                    // Ensure the SVG fits the viewport (optional)
                    SVGFitToViewPort = true // Obsolete but still functional
                };

                SheetRender renderer = new SheetRender(sheet, options);
                string svgContent;
                using (MemoryStream ms = new MemoryStream())
                {
                    renderer.ToImage(0, ms);
                    ms.Position = 0;
                    using (StreamReader reader = new StreamReader(ms))
                    {
                        svgContent = reader.ReadToEnd();
                    }
                }

                // -------------------------------------------------
                // Convert raw SVG to JSX-friendly markup
                // -------------------------------------------------
                string jsxSvg = ConvertSvgToJsx(svgContent);

                // -------------------------------------------------
                // Build the React component source
                // -------------------------------------------------
                string componentSource = GenerateReactComponent("ChartComponent", jsxSvg);

                // Write the component to file
                File.WriteAllText(componentPath, componentSource, Encoding.UTF8);
                Console.WriteLine($"React component successfully written to \"{componentPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Performs a minimal conversion of SVG markup to JSX.
        /// Handles common attribute name differences and self‑closing tags.
        /// </summary>
        static string ConvertSvgToJsx(string svg)
        {
            if (string.IsNullOrWhiteSpace(svg))
                return string.Empty;

            // Remove XML declaration if present
            svg = Regex.Replace(svg, @"<\?xml.*?\?>\s*", string.Empty, RegexOptions.Singleline);

            // Replace 'class' with 'className'
            svg = Regex.Replace(svg, @"\bclass=", "className=", RegexOptions.IgnoreCase);

            // Replace hyphenated attributes with camelCase (e.g., stroke-width -> strokeWidth)
            svg = Regex.Replace(svg, @"-(\w)", m => m.Groups[1].Value.ToUpper());

            // Replace 'for' with 'htmlFor'
            svg = Regex.Replace(svg, @"\bfor=", "htmlFor=", RegexOptions.IgnoreCase);

            // Ensure self‑closing tags are properly closed
            svg = Regex.Replace(svg, @"<(rect|path|line|polyline|polygon|circle|ellipse)([^>/]*)>", "<$1$2 />", RegexOptions.IgnoreCase);

            // Trim leading/trailing whitespace
            return svg.Trim();
        }

        /// <summary>
        /// Generates a functional React component source string that returns the supplied JSX SVG.
        /// </summary>
        static string GenerateReactComponent(string componentName, string jsxSvg)
        {
            var sb = new StringBuilder();

            sb.AppendLine("import React from 'react';");
            sb.AppendLine();
            sb.AppendLine($"const {componentName} = () => (");
            sb.AppendLine("  <>"); // React fragment to allow multiple root nodes if needed
            sb.AppendLine($"    {IndentLines(jsxSvg, 4)}");
            sb.AppendLine("  </>");
            sb.AppendLine(");");
            sb.AppendLine();
            sb.AppendLine($"export default {componentName};");

            return sb.ToString();
        }

        /// <summary>
        /// Indents each line of the input string by the specified number of spaces.
        /// </summary>
        static string IndentLines(string text, int spaces)
        {
            string indent = new string(' ', spaces);
            var lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            for (int i = 0; i < lines.Length; i++)
            {
                lines[i] = indent + lines[i];
            }
            return string.Join(Environment.NewLine, lines);
        }
    }
}