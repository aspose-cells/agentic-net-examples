// Title: Convert HTML tables to Excel (.xlsx) and keep cell tooltips as HTML comments with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert HTML table to XLSX preserving title attribute as cell comment | How to import an HTML table into an Excel workbook and retain tooltip comments using Aspose.Cells | C# extract HTML title attribute from table cells and add as HtmlNote comment in Aspose.Cells | Save HTML table to Excel with cell comments containing original HTML tooltip via Aspose.Cells | Parse HTML table with regex and create Excel comments using Aspose.Cells .NET
// Tags: HTML table to Excel conversion Aspose.Cells | cell tooltip to comment HtmlNote Aspose.Cells | Aspose.Cells add comment with HTML note C# | regex HTML parsing for Excel import C# | save workbook with comments Xlsx Aspose.Cells

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace HtmlToExcelWithComments
{
    // The example reads an HTML file, uses regular expressions to locate table rows and cells, writes each cell's plain‑text content into a new Aspose.Cells workbook, and for cells that contain a title attribute creates a comment. The comment's Note stores the tooltip text and, via reflection, the HtmlNote property is set to preserve the original HTML tooltip. Finally, the workbook is saved as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: HtmlToExcelWithComments <input.html> <output.xlsx>");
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
                string htmlContent = File.ReadAllText(htmlPath, Encoding.UTF8);
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "ImportedHtml";

                // Regular expressions to locate rows and cells.
                // This is a simple parser that works for well‑formed tables.
                // It captures optional title attribute (used as tooltip) and the inner text.
                Regex rowRegex = new Regex(@"<tr[^>]*>(.*?)</tr>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
                Regex cellRegex = new Regex(@"<t[dh][^>]*?(title\s*=\s*""([^""]*)""\s*)?[^>]*?>(.*?)</t[dh]>", RegexOptions.Singleline | RegexOptions.IgnoreCase);

                int currentRow = 0;

                foreach (Match rowMatch in rowRegex.Matches(htmlContent))
                {
                    string rowInnerHtml = rowMatch.Groups[1].Value;
                    int currentCol = 0;

                    foreach (Match cellMatch in cellRegex.Matches(rowInnerHtml))
                    {
                        // Extract tooltip (title attribute) if present.
                        string tooltip = cellMatch.Groups[2].Success ? cellMatch.Groups[2].Value : null;

                        // Extract cell text, strip any remaining HTML tags.
                        string rawCellText = cellMatch.Groups[3].Value;
                        string cellText = StripHtmlTags(rawCellText).Trim();

                        // Write the cell value.
                        sheet.Cells[currentRow, currentCol].PutValue(cellText);

                        // If a tooltip exists, create a comment and store the tooltip as HTML.
                        if (!string.IsNullOrEmpty(tooltip))
                        {
                            // Add a comment to the cell.
                            Comment comment = sheet.Comments[currentRow, currentCol];
                            comment.Note = tooltip;               // Plain‑text note.
                            // Preserve the tooltip as HTML (Aspose.Cells supports HtmlNote on GridComment,
                            // but the regular Comment class also exposes HtmlNote for consistency).
                            // If the property is not available in the used version, the line will be ignored at compile time.
                            // Hence we use reflection to set it safely.
                            SetHtmlNoteIfExists(comment, tooltip);
                        }

                        currentCol++;
                    }

                    currentRow++;
                }

                // Save the workbook.
                workbook.Save(excelPath, SaveFormat.Xlsx);
                Console.WriteLine($"HTML successfully converted to Excel. File saved at: {excelPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Removes any HTML tags from a string, leaving only plain text.
        /// </summary>
        private static string StripHtmlTags(string input)
        {
            if (string.IsNullOrEmpty(input))
                return string.Empty;

            // Simple tag remover – not a full HTML parser but sufficient for cell content.
            return Regex.Replace(input, "<.*?>", string.Empty);
        }

        /// <summary>
        /// Sets the HtmlNote property on a Comment object if the property exists.
        /// This avoids compile‑time errors on older Aspose.Cells versions where HtmlNote may be absent.
        /// </summary>
        private static void SetHtmlNoteIfExists(Comment comment, string htmlNote)
        {
            var type = comment.GetType();
            var prop = type.GetProperty("HtmlNote");
            if (prop != null && prop.CanWrite)
            {
                prop.SetValue(comment, htmlNote, null);
            }
        }
    }
}
