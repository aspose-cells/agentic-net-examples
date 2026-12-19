// Title: Convert an HTML table to Excel (XLSX) while retaining hidden rows and columns defined by CSS display:none using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert HTML table to XLSX and keep rows hidden with display:none | How to preserve hidden columns from <col> or first‑row cells when exporting HTML to Excel with Aspose.Cells | C# load HTML into a Workbook and set worksheet IsHidden for rows and columns based on CSS classes | Parse HTML for display:none styles and hide corresponding rows/columns in generated spreadsheet | Convert HTML to Excel and maintain hidden elements using regular expressions in .NET
// Tags: Aspose.Cells HTML to XLSX conversion preserving hidden rows | C# hide worksheet rows from HTML style attribute | detect CSS display:none columns in Aspose.Cells workbook | regular expression HTML parsing for hidden elements .NET | set worksheet column IsHidden based on <col> tag

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelWithHiddenRowsColumns
{
    // The example reads an HTML file, loads it into an Aspose.Cells Workbook, uses regular expressions to locate <tr>, <col>, <td> and <th> tags with a style of display:none or a class named hidden, records their zero‑based indices, marks the corresponding worksheet rows or columns as hidden (IsHidden = true), creates the output directory if necessary, saves the workbook as an XLSX file, and logs the applied hidden row and column indices.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: HtmlToExcelWithHiddenRowsColumns <input.html> <output.xlsx>");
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
                // Read the HTML content
                string htmlContent = File.ReadAllText(htmlPath);

                // Load the HTML into a workbook (Aspose.Cells parses the first table into the first worksheet)
                var loadOptions = new LoadOptions(LoadFormat.Html);
                var workbook = new Workbook(htmlPath, loadOptions);
                var worksheet = workbook.Worksheets[0];

                // -------------------------------------------------
                // 1. Process hidden rows (display:none on <tr>)
                // -------------------------------------------------
                List<int> hiddenRowIndices = GetHiddenRowIndices(htmlContent);
                foreach (int rowIdx in hiddenRowIndices)
                {
                    // Ensure the index is within the worksheet's row range
                    if (rowIdx >= 0 && rowIdx < worksheet.Cells.Rows.Count)
                    {
                        worksheet.Cells.Rows[rowIdx].IsHidden = true;
                    }
                }

                // -------------------------------------------------
                // 2. Process hidden columns (display:none on <col> or first row <td>/<th>)
                // -------------------------------------------------
                HashSet<int> hiddenColumnIndices = GetHiddenColumnIndices(htmlContent);
                foreach (int colIdx in hiddenColumnIndices)
                {
                    // Ensure the index is within the worksheet's column range
                    if (colIdx >= 0 && colIdx < worksheet.Cells.Columns.Count)
                    {
                        worksheet.Cells.Columns[colIdx].IsHidden = true;
                    }
                }

                // Ensure output directory exists
                string outputDir = Path.GetDirectoryName(excelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // -------------------------------------------------
                // Save the workbook
                // -------------------------------------------------
                workbook.Save(excelPath);
                Console.WriteLine($"Successfully converted '{htmlPath}' to '{excelPath}'.");
                Console.WriteLine($"Hidden rows applied: {string.Join(", ", hiddenRowIndices)}");
                Console.WriteLine($"Hidden columns applied: {string.Join(", ", hiddenColumnIndices)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        // Returns zero‑based indices of rows that have display:none or class="hidden"
        private static List<int> GetHiddenRowIndices(string html)
        {
            var hiddenRows = new List<int>();
            // Match all <tr ...> tags
            var trMatches = Regex.Matches(html, @"<tr\b[^>]*>", RegexOptions.IgnoreCase);
            int rowIndex = 0;
            foreach (Match match in trMatches)
            {
                string tag = match.Value;
                if (IsDisplayNone(tag) || HasHiddenClass(tag))
                {
                    hiddenRows.Add(rowIndex);
                }
                rowIndex++;
            }
            return hiddenRows;
        }

        // Returns zero‑based indices of columns that are hidden via <col> or first row cells
        private static HashSet<int> GetHiddenColumnIndices(string html)
        {
            var hiddenCols = new HashSet<int>();

            // a) <col> elements with display:none or class hidden
            var colMatches = Regex.Matches(html, @"<col\b[^>]*>", RegexOptions.IgnoreCase);
            int colPos = 0;
            foreach (Match match in colMatches)
            {
                string tag = match.Value;
                if (IsDisplayNone(tag) || HasHiddenClass(tag))
                {
                    hiddenCols.Add(colPos);
                }
                colPos++;
            }

            // b) Cells in the first <tr> that are hidden – treat their column as hidden
            var firstTrMatch = Regex.Match(html, @"<tr\b[^>]*>(.*?)</tr>", RegexOptions.IgnoreCase | RegexOptions.Singleline);
            if (firstTrMatch.Success)
            {
                string firstRowContent = firstTrMatch.Groups[1].Value;
                var cellMatches = Regex.Matches(firstRowContent, @"<(th|td)\b[^>]*>", RegexOptions.IgnoreCase);
                int cellIdx = 0;
                foreach (Match cellMatch in cellMatches)
                {
                    string cellTag = cellMatch.Value;
                    if (IsDisplayNone(cellTag) || HasHiddenClass(cellTag))
                    {
                        hiddenCols.Add(cellIdx);
                    }
                    cellIdx++;
                }
            }

            return hiddenCols;
        }

        // Checks if a tag's style attribute contains 'display:none'
        private static bool IsDisplayNone(string tag)
        {
            var styleMatch = Regex.Match(tag, @"style\s*=\s*[""']([^""']*)[""']", RegexOptions.IgnoreCase);
            if (!styleMatch.Success) return false;

            string style = styleMatch.Groups[1].Value;
            return style
                .Split(';')
                .Select(s => s.Trim().ToLowerInvariant())
                .Any(s => s.StartsWith("display:none"));
        }

        // Checks if a tag has a class attribute that includes the word 'hidden'
        private static bool HasHiddenClass(string tag)
        {
            var classMatch = Regex.Match(tag, @"class\s*=\s*[""']([^""']*)[""']", RegexOptions.IgnoreCase);
            if (!classMatch.Success) return false;

            string classAttr = classMatch.Groups[1].Value;
            var classes = classAttr.Split(new[] { ' ' }, StringSplitOptions.RemoveEmptyEntries);
            return classes.Any(c => c.Equals("hidden", StringComparison.OrdinalIgnoreCase));
        }
    }
}
