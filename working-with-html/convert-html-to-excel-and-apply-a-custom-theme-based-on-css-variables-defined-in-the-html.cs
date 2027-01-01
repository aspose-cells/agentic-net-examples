// Title: Convert HTML to XLSX with a custom Excel theme derived from CSS variables using Aspose.Cells for .NET (C#)
// Common Searches: how to load an HTML file into Aspose.Cells and preserve CSS variable colors as an Excel theme in C# | C# code to extract CSS custom properties from <style> tags and apply them to a workbook palette | Aspose.Cells example for converting HTML to Excel while mapping CSS variables to workbook colors | parse hex, rgb, and named colors from CSS variables for an Excel theme using Aspose.Cells | auto‑fit rows and columns after importing HTML into an Aspose.Cells workbook in .NET | save converted HTML as .xlsx with a custom palette using Aspose.Cells LoadOptions
// Tags: Aspose.Cells HTML to XLSX conversion with custom theme | extract CSS custom properties for Excel palette | map CSS variable colors to workbook palette | parse hex and rgb colors in C# for Excel theme | auto‑fit rows columns after HTML import Aspose.Cells | C# Aspose.Cells load HTML with HtmlLoadOptions

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelWithTheme
{
    // This C# console application reads an HTML file, extracts CSS variable definitions from <style> blocks, parses their color values (hex, rgb/rgba, or named colors), loads the HTML into an Aspose.Cells Workbook, and maps the parsed colors onto the workbook's palette. It then auto‑fits rows and columns for optimal layout and saves the result as an XLSX file, handling missing files, output directories, and parsing errors gracefully.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: HtmlToExcelWithTheme <source.html> <output.xlsx>");
                return;
            }

            string htmlPath = args[0];
            string excelPath = args[1];

            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
                return;
            }

            try
            {
                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(excelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the HTML into a workbook.
                // HtmlLoadOptions in recent versions does not expose LoadAllWorksheets/LoadActiveWorksheetOnly,
                // so we use the default behavior (loads all worksheets).
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();

                Workbook workbook = new Workbook(htmlPath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0];

                // Extract CSS variables from the HTML.
                string htmlContent = File.ReadAllText(htmlPath);
                Dictionary<string, string> cssVariables = ExtractCssVariables(htmlContent);

                if (cssVariables.Count == 0)
                {
                    Console.WriteLine("No CSS variables found. The workbook will be saved without a custom theme.");
                }
                else
                {
                    Console.WriteLine($"Found {cssVariables.Count} CSS variable(s). Applying them to the workbook palette.");

                    // Apply the extracted colors to the workbook's palette.
                    Color[] palette = workbook.Colors; // read‑only property, but the array elements are mutable
                    int index = 0;

                    foreach (var kvp in cssVariables)
                    {
                        if (index >= palette.Length)
                            break; // Palette full

                        if (TryParseHtmlColor(kvp.Value, out Color color))
                        {
                            palette[index] = color;
                            Console.WriteLine($"Palette[{index}] = {kvp.Key} -> {kvp.Value}");
                            index++;
                        }
                        else
                        {
                            Console.WriteLine($"Warning: Unable to parse color value '{kvp.Value}' for variable '{kvp.Key}'. Skipping.");
                        }
                    }

                    // No need to assign back; modifications affect the workbook directly.
                }

                // Auto‑fit rows/columns for better appearance.
                sheet.AutoFitColumns();
                sheet.AutoFitRows();

                // Save the workbook as Excel.
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Successfully saved Excel file to '{excelPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        private static Dictionary<string, string> ExtractCssVariables(string html)
        {
            var result = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase);

            // Find all <style>...</style> blocks.
            var styleBlockPattern = new Regex(@"<style[^>]*>(.*?)</style>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
            var matches = styleBlockPattern.Matches(html);

            foreach (Match match in matches)
            {
                string styleContent = match.Groups[1].Value;

                // Variable definition pattern: --var-name: value;
                var variablePattern = new Regex(@"--(?<name>[\w-]+)\s*:\s*(?<value>[^;}{]+);", RegexOptions.IgnoreCase);
                var varMatches = variablePattern.Matches(styleContent);

                foreach (Match varMatch in varMatches)
                {
                    string name = varMatch.Groups["name"].Value.Trim();
                    string value = varMatch.Groups["value"].Value.Trim();

                    if (!result.ContainsKey(name))
                    {
                        result.Add(name, value);
                    }
                }
            }

            return result;
        }

        private static bool TryParseHtmlColor(string cssValue, out Color color)
        {
            color = Color.Empty;
            if (string.IsNullOrWhiteSpace(cssValue))
                return false;

            cssValue = cssValue.Trim();

            // Hex notation
            if (cssValue.StartsWith("#"))
            {
                string hex = cssValue.Substring(1);
                if (hex.Length == 3) // #RGB -> duplicate each char
                {
                    hex = $"{hex[0]}{hex[0]}{hex[1]}{hex[1]}{hex[2]}{hex[2]}";
                }

                if (hex.Length == 6 && int.TryParse(hex, System.Globalization.NumberStyles.HexNumber, null, out int rgb))
                {
                    color = Color.FromArgb(rgb);
                    return true;
                }
            }

            // rgb() or rgba()
            var rgbMatch = Regex.Match(cssValue,
                @"rgba?\s*\(\s*(?<r>\d{1,3})\s*,\s*(?<g>\d{1,3})\s*,\s*(?<b>\d{1,3})(?:\s*,\s*(?<a>[\d\.]+))?\s*\)",
                RegexOptions.IgnoreCase);
            if (rgbMatch.Success)
            {
                if (int.TryParse(rgbMatch.Groups["r"].Value, out int r) &&
                    int.TryParse(rgbMatch.Groups["g"].Value, out int g) &&
                    int.TryParse(rgbMatch.Groups["b"].Value, out int b))
                {
                    int a = 255;
                    if (rgbMatch.Groups["a"].Success && float.TryParse(rgbMatch.Groups["a"].Value, out float af))
                    {
                        a = (int)(af * 255);
                    }

                    color = Color.FromArgb(a, r, g, b);
                    return true;
                }
            }

            // Named colors (e.g., "red")
            try
            {
                color = Color.FromName(cssValue);
                if (color.A != 0 || color.IsKnownColor)
                    return true;
            }
            catch { }

            return false;
        }
    }
}
