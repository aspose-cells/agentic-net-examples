using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Charts;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace SvgToReactComponent
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// Generates an SVG chart from an Excel workbook and embeds it into a React functional component as JSX.
        /// </summary>
        static void Main(string[] args)
        {
            // Expected arguments:
            // 1. Path to the source Excel file (must contain at least one chart)
            // 2. Path where the generated React component file will be saved (e.g., ChartComponent.jsx)
            // If arguments are missing, a sample workbook will be generated automatically.

            string excelPath;
            string jsxOutputPath;

            if (args.Length != 2)
            {
                Console.WriteLine("Usage: SvgToReactComponent <source_excel_path> <output_jsx_path>");
                Console.WriteLine("No arguments supplied – generating a sample workbook and output file.");

                // Create temporary files in the current directory
                excelPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleWorkbook.xlsx");
                jsxOutputPath = Path.Combine(Directory.GetCurrentDirectory(), "SampleChartComponent.jsx");

                try
                {
                    CreateSampleWorkbook(excelPath);
                    Console.WriteLine($"Sample workbook created at '{excelPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
                    Environment.Exit(1);
                }
            }
            else
            {
                excelPath = args[0];
                jsxOutputPath = args[1];
            }

            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Find the first chart in the workbook (any worksheet)
                Chart chart = FindFirstChart(workbook);
                if (chart == null)
                {
                    Console.WriteLine("Error: No chart found in the provided workbook.");
                    Environment.Exit(1);
                }

                // Export the chart to SVG using ImageOrPrintOptions
                string svgContent = ExportChartToSvg(chart);

                // Convert raw SVG to JSX-friendly markup
                string jsxSvg = ConvertSvgToJsx(svgContent);

                // Build the React component source
                string componentName = Path.GetFileNameWithoutExtension(jsxOutputPath);
                string componentSource = BuildReactComponent(componentName, jsxSvg);

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(jsxOutputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write the component to the target file
                File.WriteAllText(jsxOutputPath, componentSource, Encoding.UTF8);
                Console.WriteLine($"React component '{componentName}' successfully created at '{jsxOutputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Creates a simple workbook with sample data and a column chart.
        /// </summary>
        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Sample data
            ws.Cells["A1"].PutValue("Category");
            ws.Cells["B1"].PutValue("Value");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["A3"].PutValue("Orange");
            ws.Cells["B3"].PutValue(80);
            ws.Cells["A4"].PutValue("Banana");
            ws.Cells["B4"].PutValue(150);

            // Add a column chart
            int chartIndex = ws.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = ws.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            wb.Save(path, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Searches all worksheets for the first chart and returns it.
        /// </summary>
        private static Chart FindFirstChart(Workbook workbook)
        {
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (sheet.Charts.Count > 0)
                {
                    return sheet.Charts[0];
                }
            }
            return null;
        }

        /// <summary>
        /// Exports the supplied chart to an SVG string.
        /// </summary>
        private static string ExportChartToSvg(Chart chart)
        {
            try
            {
                // Configure image options for SVG output
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Svg
                };

                // Use a memory stream to avoid temporary files
                using (MemoryStream svgStream = new MemoryStream())
                {
                    // Export chart to the stream
                    chart.ToImage(svgStream, options);
                    svgStream.Position = 0;

                    using (StreamReader reader = new StreamReader(svgStream))
                    {
                        string svg = reader.ReadToEnd();
                        if (string.IsNullOrWhiteSpace(svg))
                        {
                            throw new InvalidOperationException("Generated SVG content is empty.");
                        }
                        return svg;
                    }
                }
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Failed to export chart to SVG: {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Transforms raw SVG markup into JSX-friendly syntax.
        /// - Replaces 'class' attributes with 'className'.
        /// - Converts XML namespace declarations to React-friendly format.
        /// - Ensures self-closing tags are properly formatted.
        /// </summary>
        private static string ConvertSvgToJsx(string svg)
        {
            try
            {
                // Remove XML declaration if present (React does not need it)
                svg = Regex.Replace(svg, @"<\?xml.*?\?>\s*", string.Empty, RegexOptions.Singleline);

                // Replace 'class=' with 'className='
                svg = Regex.Replace(svg, @"\bclass=", "className=", RegexOptions.IgnoreCase);

                // Replace hyphenated attribute names with camelCase
                svg = Regex.Replace(svg,
                    @"\b(stroke-width|stroke-linecap|stroke-linejoin|stroke-miterlimit|fill-rule|clip-rule|font-size|font-family|font-weight|text-anchor|viewBox)\b",
                    m => ToCamelCase(m.Value));

                // Self‑close empty tags
                svg = Regex.Replace(svg, @"<(\w+)([^>]*)>\s*</\1>", "<$1$2 />", RegexOptions.Singleline);

                return svg.Trim();
            }
            catch (Exception ex)
            {
                throw new InvalidOperationException($"Failed to convert SVG to JSX: {ex.Message}", ex);
            }
        }

        /// <summary>
        /// Converts a hyphenated SVG attribute name to camelCase (e.g., stroke-width → strokeWidth).
        /// </summary>
        private static string ToCamelCase(string hyphenated)
        {
            string[] parts = hyphenated.Split('-');
            if (parts.Length == 1) return hyphenated; // already camelCase

            StringBuilder sb = new StringBuilder(parts[0]);
            for (int i = 1; i < parts.Length; i++)
            {
                if (parts[i].Length > 0)
                {
                    sb.Append(char.ToUpperInvariant(parts[i][0]));
                    if (parts[i].Length > 1)
                        sb.Append(parts[i].Substring(1));
                }
            }
            return sb.ToString();
        }

        /// <summary>
        /// Generates the full source code of a React functional component that returns the supplied JSX SVG.
        /// </summary>
        private static string BuildReactComponent(string componentName, string jsxSvg)
        {
            // Ensure the component name is a valid identifier (remove invalid chars, capitalize first letter)
            componentName = MakeValidIdentifier(componentName);

            // Template for the component
            return
$@"import React from 'react';

const {componentName} = (props) => (
    {IndentLines(jsxSvg, 4)}
);

export default {componentName};
";
        }

        /// <summary>
        /// Makes a string a valid C# identifier (used for the component name).
        /// Removes spaces and non‑alphanumeric characters, capitalizes the first character.
        /// </summary>
        private static string MakeValidIdentifier(string raw)
        {
            // Remove any characters that are not letters, digits, or underscore
            string cleaned = Regex.Replace(raw, @"[^\w]", string.Empty);
            if (string.IsNullOrEmpty(cleaned))
                cleaned = "SvgComponent";

            // Capitalize first character
            return char.ToUpperInvariant(cleaned[0]) + cleaned.Substring(1);
        }

        /// <summary>
        /// Indents each line of the supplied text by the given number of spaces.
        /// </summary>
        private static string IndentLines(string text, int spaces)
        {
            string indent = new string(' ', spaces);
            string[] lines = text.Split(new[] { "\r\n", "\n" }, StringSplitOptions.None);
            for (int i = 0; i < lines.Length; i++)
            {
                lines[i] = indent + lines[i];
            }
            return string.Join(Environment.NewLine, lines);
        }
    }
}