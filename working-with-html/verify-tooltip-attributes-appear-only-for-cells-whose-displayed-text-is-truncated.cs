// Title: C# code to verify Aspose.Cells HTML export adds a title tooltip only for truncated cell text
// Common Searches: how to check if Aspose.Cells adds a title attribute to truncated cells in HTML export using C# | C# Aspose.Cells export to HTML verify tooltip appears only for overflow text | detect truncated cell text in Aspose.Cells HTML output with title tooltip | Aspose.Cells HTMLSaveOptions column width truncation tooltip verification C# | programmatically confirm tooltip presence on long text cells after Aspose.Cells HTML export
// Tags: tooltip generation for truncated cells Aspose.Cells | column width truncation detection Aspose.Cells C# | HTMLSaveOptions title attribute handling Aspose.Cells | verify overflow text tooltip Aspose.Cells HTML | cell text truncation check Aspose.Cells export

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace TooltipTruncationVerification
{
    // The sample creates a workbook with a short and a long string, narrows column A to force truncation, exports the sheet to HTML via HtmlSaveOptions, reads the generated HTML from a memory stream, and inspects each <td> element for a title attribute. It confirms that the short‑text cell lacks a tooltip while the truncated long‑text cell includes one, printing the verification result and optionally saving the HTML file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a workbook with two rows.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Short text – should fit the column.
                cells["A1"].PutValue("Short");

                // Long text – will be truncated when column width is small.
                cells["A2"].PutValue("This is a very long text that will not fit the column width");

                // 2. Set a narrow column width (in characters). 5 characters is enough to cause truncation.
                sheet.Cells.SetColumnWidth(0, 5); // Column A

                // 3. Export the worksheet to HTML using HtmlSaveOptions.
                HtmlSaveOptions saveOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true
                    // ExportCellValueAsHtml is not a valid property; omitted.
                };

                // Save to a memory stream to avoid file I/O.
                using (MemoryStream htmlStream = new MemoryStream())
                {
                    workbook.Save(htmlStream, saveOptions);
                    htmlStream.Position = 0;

                    // 4. Read the generated HTML.
                    string htmlContent;
                    using (StreamReader reader = new StreamReader(htmlStream, Encoding.UTF8))
                    {
                        htmlContent = reader.ReadToEnd();
                    }

                    // 5. Simple verification:
                    // Look for <td ...> elements that contain a title attribute.
                    // The cell that is truncated (A2) should have a title attribute,
                    // while the cell that fits (A1) should not.
                    bool a1HasTooltip = CellHasTooltip(htmlContent, row: 1, column: 1); // A1 -> row 1, col 1
                    bool a2HasTooltip = CellHasTooltip(htmlContent, row: 2, column: 1); // A2 -> row 2, col 1

                    Console.WriteLine("Verification Results:");
                    Console.WriteLine($"Cell A1 (short text) has tooltip: {a1HasTooltip}");
                    Console.WriteLine($"Cell A2 (long text) has tooltip: {a2HasTooltip}");

                    if (!a1HasTooltip && a2HasTooltip)
                    {
                        Console.WriteLine("SUCCESS: Tooltip appears only for the truncated cell.");
                    }
                    else
                    {
                        Console.WriteLine("FAILURE: Tooltip verification did not meet expectations.");
                    }

                    // Optional: write the HTML to a file for manual inspection.
                    string outputPath = "ExportedGrid.html";
                    try
                    {
                        File.WriteAllText(outputPath, htmlContent, Encoding.UTF8);
                        Console.WriteLine($"HTML output saved to {outputPath}");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to write HTML file: {ex.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        /// <param name="html">Full HTML string.</param>
        /// <param name="row">1‑based row index (e.g., 1 for first row).</param>
        /// <param name="column">1‑based column index (e.g., 1 for column A).</param>
        /// <returns>True if the cell's &lt;td&gt; element contains a title attribute; otherwise false.</returns>
        private static bool CellHasTooltip(string html, int row, int column)
        {
            // Split the HTML into rows.
            string[] rows = html.Split(new[] { "<tr", "</tr>" }, StringSplitOptions.RemoveEmptyEntries);
            int currentRow = 0;

            foreach (string rowSegment in rows)
            {
                // Skip non‑data rows (e.g., header rows).
                if (!rowSegment.TrimStart().StartsWith(">"))
                    continue;

                currentRow++;
                if (currentRow != row)
                    continue;

                // Inside the target row, split cells.
                string[] cells = rowSegment.Split(new[] { "<td", "</td>" }, StringSplitOptions.RemoveEmptyEntries);
                int currentCol = 0;

                foreach (string cellSegment in cells)
                {
                    // The split leaves the attribute part after "<td".
                    if (!cellSegment.TrimStart().StartsWith(">"))
                        continue;

                    currentCol++;
                    if (currentCol != column)
                        continue;

                    // Check for title attribute.
                    return cellSegment.Contains("title=\"");
                }
            }

            // Cell not found – treat as no tooltip.
            return false;
        }
    }
}
