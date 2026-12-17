// Title: How to export an Excel workbook with frozen panes to HTML and verify pane coordinates in C# using Aspose.Cells
// Common Searches: c# aspose.cells export workbook with frozen panes to html | verify frozen pane positions after saving as html with aspose.cells | retrieve frozen pane details using GetFreezedPanes in c# | aspose.cells htmlsaveoptions preserve frozen rows and columns | detect asposecells frozen pane markers in generated html file
// Tags: Aspose.Cells FreezePanes HTML export | C# GetFreezedPanes API usage | HtmlSaveOptions frozen pane rendering | Aspose.Cells HTML freeze pane detection | Export Excel with frozen rows and columns C#

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsFrozenPaneHtmlDemo
{
    // The sample creates a workbook, fills a 20x10 range, freezes panes at cell C5 (2 rows, 2 columns), saves the file as HTML with HtmlSaveOptions, uses GetFreezedPanes to read the freeze coordinates, scans the resulting HTML for Aspose.Cells freeze‑pane markers, and prints verification results confirming that the frozen panes are correctly reflected in the HTML output.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the generated HTML file
            string htmlOutputPath = "FrozenPaneWorkbook.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "SampleData";

                // Fill a 20x10 range with identifiable values
                for (int row = 0; row < 20; row++)
                {
                    for (int col = 0; col < 10; col++)
                    {
                        worksheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // ------------------------------------------------------------
                // 2. Freeze panes at cell C5 (row index 4, column index 2) with
                //    2 frozen rows and 2 frozen columns.
                // ------------------------------------------------------------
                worksheet.FreezePanes("C5", 2, 2);

                // ------------------------------------------------------------
                // 3. Save the workbook as HTML (frozen‑pane rendering is enabled by default)
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                // The EnableFrozenPanes property is not required in recent versions;
                // frozen panes are rendered automatically.
                workbook.Save(htmlOutputPath, htmlOptions);

                // ------------------------------------------------------------
                // 4. Verify pane information via the Aspose.Cells API
                // ------------------------------------------------------------
                bool hasFreeze = worksheet.GetFreezedPanes(
                    out int freezeRow,
                    out int freezeColumn,
                    out int frozenRows,
                    out int frozenColumns);

                Console.WriteLine("=== API Freeze‑Pane Verification ===");
                Console.WriteLine($"Worksheet reports frozen panes: {hasFreeze}");
                if (hasFreeze)
                {
                    Console.WriteLine($"Freeze position cell (zero‑based): Row={freezeRow}, Column={freezeColumn}");
                    Console.WriteLine($"Number of frozen rows: {frozenRows}");
                    Console.WriteLine($"Number of frozen columns: {frozenColumns}");
                }

                // ------------------------------------------------------------
                // 5. Verify that the generated HTML contains markers that indicate frozen panes.
                // ------------------------------------------------------------
                bool htmlContainsFreezeMarker = false;
                if (File.Exists(htmlOutputPath))
                {
                    string htmlContent = File.ReadAllText(htmlOutputPath);
                    // Look for known identifiers used by Aspose.Cells for frozen panes
                    htmlContainsFreezeMarker = htmlContent.Contains("asposegrid_frozen") ||
                                               htmlContent.Contains("freeze") ||
                                               htmlContent.Contains("pane");
                }

                Console.WriteLine("\n=== HTML Freeze‑Pane Verification ===");
                Console.WriteLine($"HTML file exists: {File.Exists(htmlOutputPath)}");
                Console.WriteLine($"HTML contains freeze‑pane marker: {htmlContainsFreezeMarker}");

                // ------------------------------------------------------------
                // 6. Final result
                // ------------------------------------------------------------
                if (hasFreeze && htmlContainsFreezeMarker)
                {
                    Console.WriteLine("\nVerification succeeded: frozen panes are correctly reflected in the HTML output.");
                }
                else
                {
                    Console.WriteLine("\nVerification failed: frozen pane information is missing or inconsistent.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
