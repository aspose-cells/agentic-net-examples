// Title: Convert HTML to Excel and add a hyperlinked Table of Contents sheet using Aspose.Cells for .NET
// Common Searches: how to import an HTML file into an Excel workbook with Aspose.Cells in C# | create a table of contents worksheet from HTML headings using Aspose.Cells | add hyperlinks from a TOC sheet to source rows after loading HTML in Aspose.Cells | extract h1‑h6 headings from HTML and map them to Excel rows in C# | auto‑fit columns and rows after generating a TOC sheet with Aspose.Cells
// Tags: HTML to Excel conversion Aspose.Cells C# | table of contents worksheet generation Aspose.Cells | heading extraction from HTML C# | hyperlink cells to source sheet Aspose.Cells | auto fit columns rows Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Net;
using System.Text.RegularExpressions;
using Aspose.Cells;
using System.Drawing;

namespace HtmlToExcelWithToc
{
    // The sample loads an HTML file into an Aspose.Cells Workbook, parses <h1>‑<h6> tags with regex, matches each heading to its row in the imported sheet, creates a new "Table of Contents" worksheet, writes indented heading entries, adds hyperlinks that point to the corresponding rows in the source sheet, auto‑fits columns and rows for readability, and saves the workbook as an XLSX file.
    class Program
    {
        private class HeadingInfo
        {
            public int Level { get; set; }          // 1 for <h1>, 2 for <h2>, etc.
            public string Text { get; set; } = string.Empty; // Heading text.
            public int SheetRowIndex { get; set; }  // Zero‑based row index where the heading appears in the worksheet after import.
        }

        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine input and output file paths.
            // ------------------------------------------------------------
            string inputHtmlPath = args.Length > 0 ? args[0] : "input.html";
            string outputExcelPath = args.Length > 1 ? args[1] : "output.xlsx";

            if (!File.Exists(inputHtmlPath))
            {
                Console.WriteLine($"Error: HTML file not found at '{inputHtmlPath}'.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 2. Load the HTML file into an Aspose.Cells Workbook.
                // ------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                Workbook workbook = new Workbook(inputHtmlPath, loadOptions);
                Worksheet sourceSheet = workbook.Worksheets[0]; // The HTML is imported into the first sheet.

                // ------------------------------------------------------------
                // 3. Parse the HTML file to collect heading information.
                // ------------------------------------------------------------
                List<HeadingInfo> headings = ExtractHeadingsFromHtml(inputHtmlPath);

                // ------------------------------------------------------------
                // 4. Map each heading to the row index where it appears in the worksheet.
                // ------------------------------------------------------------
                MapHeadingsToRows(sourceSheet, headings);

                // ------------------------------------------------------------
                // 5. Create a Table of Contents worksheet.
                // ------------------------------------------------------------
                Worksheet tocSheet = workbook.Worksheets.Add("Table of Contents");
                PopulateTableOfContents(tocSheet, sourceSheet.Name, headings);

                // ------------------------------------------------------------
                // 6. Auto‑fit columns and rows for better readability.
                // ------------------------------------------------------------
                tocSheet.AutoFitColumns();
                tocSheet.AutoFitRows();

                // ------------------------------------------------------------
                // 7. Save the resulting workbook.
                // ------------------------------------------------------------
                string outputDir = Path.GetDirectoryName(outputExcelPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputExcelPath, SaveFormat.Xlsx);
                Console.WriteLine($"Success: Excel file saved to '{outputExcelPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static List<HeadingInfo> ExtractHeadingsFromHtml(string htmlPath)
        {
            var headings = new List<HeadingInfo>();
            string htmlContent;

            try
            {
                htmlContent = File.ReadAllText(htmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to read HTML file: {ex.Message}");
                return headings;
            }

            // Regex to match <h1>…</h1> through <h6>…</h6> (case‑insensitive, single‑line)
            var matches = Regex.Matches(
                htmlContent,
                @"<(h[1-6])[^>]*>(.*?)</\1>",
                RegexOptions.IgnoreCase | RegexOptions.Singleline);

            foreach (Match match in matches)
            {
                string tag = match.Groups[1].Value.ToLower(); // e.g., "h2"
                int level = int.Parse(tag.Substring(1));      // "h2" -> 2
                string innerHtml = match.Groups[2].Value;

                // Strip any remaining tags inside the heading and decode HTML entities
                string text = Regex.Replace(innerHtml, "<.*?>", string.Empty);
                text = WebUtility.HtmlDecode(text).Trim();

                if (!string.IsNullOrEmpty(text))
                {
                    headings.Add(new HeadingInfo
                    {
                        Level = level,
                        Text = text,
                        SheetRowIndex = -1 // placeholder; will be filled later.
                    });
                }
            }

            return headings;
        }

        private static void MapHeadingsToRows(Worksheet sheet, List<HeadingInfo> headings)
        {
            if (headings == null || headings.Count == 0)
                return;

            int maxRow = sheet.Cells.MaxDataRow;
            int maxCol = sheet.Cells.MaxDataColumn;
            int headingIndex = 0;

            for (int row = 0; row <= maxRow && headingIndex < headings.Count; row++)
            {
                for (int col = 0; col <= maxCol && headingIndex < headings.Count; col++)
                {
                    var cell = sheet.Cells[row, col];
                    if (cell.Type == CellValueType.IsString)
                    {
                        string cellText = cell.StringValue.Trim();
                        if (string.Equals(cellText, headings[headingIndex].Text, StringComparison.Ordinal))
                        {
                            headings[headingIndex].SheetRowIndex = row;
                            headingIndex++;
                        }
                    }
                }
            }
            // Unmatched headings keep SheetRowIndex = -1.
        }

        private static void PopulateTableOfContents(Worksheet tocSheet, string sourceSheetName, List<HeadingInfo> headings)
        {
            const int startRow = 0;
            const int startColumn = 0;

            for (int i = 0; i < headings.Count; i++)
            {
                var heading = headings[i];
                int row = startRow + i;
                int col = startColumn;

                // Indent based on heading level (h1 = no indent, h2 = 1 level, etc.)
                int indentSpaces = (heading.Level - 1) * 4;
                string displayText = new string(' ', indentSpaces) + heading.Text;

                // Write the display text.
                tocSheet.Cells[row, col].PutValue(displayText);

                // If we have a valid row index in the source sheet, add a hyperlink.
                if (heading.SheetRowIndex >= 0)
                {
                    int excelRow = heading.SheetRowIndex + 1; // Excel rows are 1‑based.
                    string address = $"'{sourceSheetName}'!A{excelRow}";
                    tocSheet.Hyperlinks.Add(row, col, row, col, address);

                    // Style the hyperlink (blue & underlined).
                    Style style = tocSheet.Workbook.CreateStyle();
                    style.Font.Color = Color.Blue;
                    style.Font.Underline = FontUnderlineType.Single;
                    tocSheet.Cells[row, col].SetStyle(style);
                }
            }
        }
    }
}
