// Title: Convert an HTML table to an Excel file and map CSS text‑align to cell horizontal alignment using Aspose.Cells for C#
// Common Searches: c# convert html table to xlsx with Aspose.Cells preserving colspan and rowspan | apply css text-align values to Aspose.Cells cell alignment in C# | how to map legacy align attribute to Excel cell alignment using Aspose.Cells | read html file and export first table to Excel with cell styles in C# | use regex to extract table rows from html for Aspose.Cells conversion
// Tags: html table to xlsx conversion aspose.cells c# | css text-align to excel horizontal alignment aspose.cells | colspan rowspan merging aspose.cells worksheet | regex html table parsing c# | cell style application aspose.cells c#

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelConverter
{
    // The example reads an HTML file, extracts the first <table> using regular expressions, writes each cell's plain text to an Aspose.Cells worksheet, applies horizontal alignment based on the CSS 'text-align' style or the legacy 'align' attribute, merges cells according to colspan and rowspan, auto‑fits rows and columns, and saves the result as an .xlsx file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No input HTML file specified.");
                Console.WriteLine("Usage: HtmlToExcelConverter.exe <inputHtmlPath> [outputExcelPath]");
                return;
            }

            string htmlPath = args[0];
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"Error: The file \"{htmlPath}\" does not exist.");
                return;
            }

            string excelPath = args.Length > 1
                ? args[1]
                : Path.Combine(Directory.GetCurrentDirectory(), "output.xlsx");

            try
            {
                // Load the HTML content.
                string htmlContent = File.ReadAllText(htmlPath);

                // Simple regex‑based parsing of the first <table> element.
                var tableMatch = Regex.Match(htmlContent, @"<table[^>]*>(.*?)</table>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                if (!tableMatch.Success)
                {
                    Console.WriteLine("Error: No <table> element found in the HTML file.");
                    return;
                }

                string tableHtml = tableMatch.Groups[1].Value;

                // Create a new workbook.
                var workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                int currentRow = 0;

                // Find all rows.
                var rowMatches = Regex.Matches(tableHtml, @"<tr[^>]*>(.*?)</tr>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                foreach (Match rowMatch in rowMatches)
                {
                    string rowHtml = rowMatch.Groups[1].Value;
                    int currentColumn = 0;

                    // Find all cells (<td> or <th>).
                    var cellMatches = Regex.Matches(rowHtml, @"<(td|th)([^>]*)>(.*?)</\1>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                    foreach (Match cellMatch in cellMatches)
                    {
                        string tagName = cellMatch.Groups[1].Value.ToLowerInvariant(); // td or th
                        string attributes = cellMatch.Groups[2].Value;
                        string innerHtml = cellMatch.Groups[3].Value;

                        // Extract plain text.
                        string cellText = Regex.Replace(innerHtml, "<.*?>", string.Empty);
                        cellText = System.Net.WebUtility.HtmlDecode(cellText).Trim();

                        // Write value.
                        Cell cell = cells[currentRow, currentColumn];
                        cell.PutValue(cellText);

                        // Alignment from style attribute.
                        string styleAttr = GetAttributeValue(attributes, "style");
                        if (!string.IsNullOrEmpty(styleAttr))
                        {
                            var alignMatch = Regex.Match(styleAttr, @"text-align\s*:\s*(left|center|right|justify)", RegexOptions.IgnoreCase);
                            if (alignMatch.Success)
                            {
                                ApplyHorizontalAlignment(cell, alignMatch.Groups[1].Value.ToLowerInvariant());
                            }
                        }

                        // Alignment from legacy align attribute.
                        string alignAttr = GetAttributeValue(attributes, "align");
                        if (!string.IsNullOrEmpty(alignAttr))
                        {
                            ApplyHorizontalAlignment(cell, alignAttr.ToLowerInvariant());
                        }

                        // Handle colspan / rowspan.
                        int colspan = GetIntAttribute(attributes, "colspan", 1);
                        int rowspan = GetIntAttribute(attributes, "rowspan", 1);
                        if (colspan > 1 || rowspan > 1)
                        {
                            sheet.Cells.Merge(currentRow, currentColumn, rowspan, colspan);
                        }

                        // Advance column index, taking colspan into account.
                        currentColumn += colspan;
                    }

                    currentRow++;
                }

                // Auto‑fit for better appearance.
                sheet.AutoFitColumns();
                sheet.AutoFitRows();

                // Save the workbook.
                workbook.Save(excelPath);
                Console.WriteLine($"Success: HTML has been converted to Excel and saved as \"{excelPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        private static void ApplyHorizontalAlignment(Cell cell, string alignValue)
        {
            Style style = cell.GetStyle();

            switch (alignValue)
            {
                case "left":
                    style.HorizontalAlignment = TextAlignmentType.Left;
                    break;
                case "center":
                    style.HorizontalAlignment = TextAlignmentType.Center;
                    break;
                case "right":
                    style.HorizontalAlignment = TextAlignmentType.Right;
                    break;
                case "justify":
                    style.HorizontalAlignment = TextAlignmentType.Justify;
                    break;
                default:
                    // Unknown value – leave default alignment.
                    break;
            }

            cell.SetStyle(style);
        }

        /// <summary>
        /// Retrieves an integer attribute from a tag attribute string, returning a default value if parsing fails.
        /// </summary>
        private static int GetIntAttribute(string attributeString, string attributeName, int defaultValue)
        {
            string attr = GetAttributeValue(attributeString, attributeName);
            if (int.TryParse(attr, out int result) && result > 0)
                return result;
            return defaultValue;
        }

        /// <summary>
        /// Extracts the value of a named attribute from a raw attribute string.
        /// </summary>
        private static string GetAttributeValue(string attributeString, string attributeName)
        {
            var match = Regex.Match(attributeString, $@"{attributeName}\s*=\s*[""']?(?<val>[^""'\s>]+)", RegexOptions.IgnoreCase);
            return match.Success ? match.Groups["val"].Value : string.Empty;
        }
    }
}
