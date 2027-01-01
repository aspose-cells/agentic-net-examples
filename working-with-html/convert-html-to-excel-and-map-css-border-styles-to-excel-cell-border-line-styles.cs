using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelBorderMapper
{
    class Program
    {
        // Mapping from CSS border-style values to Aspose.Cells CellBorderType
        private static readonly Dictionary<string, CellBorderType> CssToExcelBorderStyle = new Dictionary<string, CellBorderType>(StringComparer.OrdinalIgnoreCase)
        {
            { "none", CellBorderType.None },
            { "solid", CellBorderType.Thin },
            { "dotted", CellBorderType.Dotted },
            { "dashed", CellBorderType.Dashed },
            { "double", CellBorderType.Double },
            { "groove", CellBorderType.Medium },
            { "ridge", CellBorderType.Medium },
            { "inset", CellBorderType.Medium },
            { "outset", CellBorderType.Medium }
        };

        static void Main(string[] args)
        {
            // Input and output paths – adjust as needed
            string htmlPath = "input.html";
            string excelPath = "output.xlsx";

            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"HTML file not found: {htmlPath}");
                return;
            }

            try
            {
                // Load the HTML into a workbook (basic conversion)
                HtmlLoadOptions loadOptions = new HtmlLoadOptions();
                Workbook workbook = new Workbook(htmlPath, loadOptions);
                Worksheet sheet = workbook.Worksheets[0];

                // Read the HTML content as text
                string htmlContent;
                try
                {
                    htmlContent = File.ReadAllText(htmlPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to read HTML file: {ex.Message}");
                    return;
                }

                // Extract the first <table> element
                var tableMatch = Regex.Match(htmlContent, @"<table[^>]*>(.*?)</table>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                if (!tableMatch.Success)
                {
                    Console.WriteLine("No <table> element found in the HTML. Saving workbook as is.");
                    workbook.Save(excelPath);
                    return;
                }

                string tableHtml = tableMatch.Groups[1].Value;

                // Extract rows (<tr>)
                var rowMatches = Regex.Matches(tableHtml, @"<tr[^>]*>(.*?)</tr>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                if (rowMatches.Count == 0)
                {
                    Console.WriteLine("No table rows found. Saving workbook as is.");
                    workbook.Save(excelPath);
                    return;
                }

                for (int rowIndex = 0; rowIndex < rowMatches.Count; rowIndex++)
                {
                    string rowHtml = rowMatches[rowIndex].Groups[1].Value;

                    // Extract cells (<td> or <th>)
                    var cellMatches = Regex.Matches(rowHtml, @"<(td|th)([^>]*)>(.*?)</\1>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                    for (int colIndex = 0; colIndex < cellMatches.Count; colIndex++)
                    {
                        string cellAttributes = cellMatches[colIndex].Groups[2].Value;

                        // Get the style attribute value, if any
                        var styleAttrMatch = Regex.Match(cellAttributes, @"style\s*=\s*""([^""]*)""", RegexOptions.IgnoreCase);
                        if (!styleAttrMatch.Success) continue;

                        string styleAttr = styleAttrMatch.Groups[1].Value;
                        if (string.IsNullOrWhiteSpace(styleAttr)) continue;

                        // Create a new style based on the existing cell style
                        Style cellStyle = workbook.CreateStyle();
                        cellStyle.Copy(sheet.Cells[rowIndex, colIndex].GetStyle());

                        // Parse individual border declarations and apply them
                        ParseAndApplyBorder(styleAttr, cellStyle);

                        // Apply the style to the cell
                        sheet.Cells[rowIndex, colIndex].SetStyle(cellStyle);
                    }
                }

                // Save the final workbook
                workbook.Save(excelPath);
                Console.WriteLine($"HTML successfully converted to Excel with border mapping: {excelPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Parses a CSS style string and applies border settings to the provided Aspose.Cells Style object.
        /// </summary>
        private static void ParseAndApplyBorder(string cssStyle, Style style)
        {
            // Split the style string into individual declarations
            var declarations = cssStyle.Split(new[] { ';' }, StringSplitOptions.RemoveEmptyEntries);
            foreach (var decl in declarations)
            {
                var parts = decl.Split(new[] { ':' }, 2);
                if (parts.Length != 2) continue;

                string property = parts[0].Trim().ToLowerInvariant();
                string value = parts[1].Trim();

                // Handle generic border (applies to all sides)
                if (property == "border")
                {
                    ApplyBorderToSide(value, style, BorderType.BottomBorder);
                    ApplyBorderToSide(value, style, BorderType.TopBorder);
                    ApplyBorderToSide(value, style, BorderType.LeftBorder);
                    ApplyBorderToSide(value, style, BorderType.RightBorder);
                }
                else if (property == "border-top")
                {
                    ApplyBorderToSide(value, style, BorderType.TopBorder);
                }
                else if (property == "border-bottom")
                {
                    ApplyBorderToSide(value, style, BorderType.BottomBorder);
                }
                else if (property == "border-left")
                {
                    ApplyBorderToSide(value, style, BorderType.LeftBorder);
                }
                else if (property == "border-right")
                {
                    ApplyBorderToSide(value, style, BorderType.RightBorder);
                }
                // Additional CSS properties (e.g., border-color) could be handled here if needed
            }
        }

        /// <summary>
        /// Parses a single CSS border value (e.g., "1px solid #ff0000") and applies it to the specified border side.
        /// </summary>
        private static void ApplyBorderToSide(string borderValue, Style style, BorderType borderType)
        {
            if (string.IsNullOrWhiteSpace(borderValue)) return;

            // Split the border value components (width, style, color)
            var tokens = borderValue.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            if (tokens.Length == 0) return;

            string widthToken = null;
            string styleToken = null;
            string colorToken = null;

            foreach (var token in tokens)
            {
                // Identify width (ends with "px" or "pt")
                if (token.EndsWith("px", StringComparison.OrdinalIgnoreCase) ||
                    token.EndsWith("pt", StringComparison.OrdinalIgnoreCase))
                {
                    widthToken = token;
                }
                // Identify color (starts with # or is a known color name)
                else if (token.StartsWith("#") || IsKnownColorName(token))
                {
                    colorToken = token;
                }
                else
                {
                    // Assume remaining token is the style
                    styleToken = token;
                }
            }

            // Map CSS style to Excel line style
            if (!string.IsNullOrEmpty(styleToken) && CssToExcelBorderStyle.TryGetValue(styleToken, out CellBorderType lineStyle))
            {
                style.Borders[borderType].LineStyle = lineStyle;
            }
            else
            {
                // Default to Thin if style not recognized
                style.Borders[borderType].LineStyle = CellBorderType.Thin;
            }

            // Apply color if present
            if (!string.IsNullOrEmpty(colorToken))
            {
                try
                {
                    Color clr = ColorTranslator.FromHtml(colorToken);
                    style.Borders[borderType].Color = clr;
                }
                catch
                {
                    // If color parsing fails, ignore and keep default
                }
            }

            // Width handling – Aspose.Cells does not expose direct width, but thicker line styles can be used.
            // For simplicity, we ignore width here.
        }

        /// <summary>
        /// Checks whether a token matches a known .NET color name.
        /// </summary>
        private static bool IsKnownColorName(string token)
        {
            try
            {
                Color.FromName(token);
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}