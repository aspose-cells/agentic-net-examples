// Title: Export a worksheet to HTML with Aspose.Cells and verify each <td> has a data‑cell attribute using C#
// Common Searches: how to use Aspose.Cells in C# to export a worksheet as a single HTML file with data‑cell attributes on table cells | C# code to check that every <td> element in Aspose.Cells generated HTML contains a data‑cell attribute | verify Aspose.Cells HTML output includes data‑cell attribute for each cell using regular expressions in .NET | Aspose.Cells HtmlSaveOptions ExportActiveWorksheetOnly example with cell metadata | read generated HTML from Aspose.Cells and validate td attributes programmatically in C#
// Tags: Aspose.Cells HTML export with cell metadata attributes | C# regular expression validation of td data-cell in exported HTML | HtmlSaveOptions ExportActiveWorksheetOnly configuration | programmatic verification of HTML table cells from Aspose.Cells | data-cell attribute presence check in Aspose.Cells HTML output

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace AsposeCellsHtmlVerification
{
    // The sample creates a simple workbook, populates a 2 × 3 table, and saves it as XLSX. It then exports the active worksheet to a single HTML file using Aspose.Cells HtmlSaveOptions (images embedded as Base64). The generated HTML is read, all opening <td> tags are located with a regular expression, and each tag is inspected for a case‑insensitive data‑cell attribute. Missing attributes are logged and a final success/failure message is displayed.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for the temporary workbook and the generated HTML file
                string workbookPath = "sample.xlsx";
                string htmlPath = "sample.html";

                // ------------------------------------------------------------
                // 1. Create a simple workbook with some data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate a small table (2 columns x 3 rows)
                sheet.Cells["A1"].PutValue("Header1");
                sheet.Cells["B1"].PutValue("Header2");
                sheet.Cells["A2"].PutValue("Row1Col1");
                sheet.Cells["B2"].PutValue("Row1Col2");
                sheet.Cells["A3"].PutValue("Row2Col1");
                sheet.Cells["B3"].PutValue("Row2Col2");

                // Save the workbook as an Excel file (optional, just for reference)
                workbook.Save(workbookPath, SaveFormat.Xlsx);

                // ------------------------------------------------------------
                // 2. Export the worksheet to HTML
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export the whole worksheet as a single HTML table
                    ExportActiveWorksheetOnly = true,
                    // Keep the generated HTML in a single file (no external resources)
                    ExportImagesAsBase64 = true
                };

                workbook.Save(htmlPath, htmlOptions);
                Console.WriteLine($"Workbook exported to HTML: {Path.GetFullPath(htmlPath)}");

                // ------------------------------------------------------------
                // 3. Load the generated HTML and verify each <td> has a data-cell attribute
                // ------------------------------------------------------------
                if (!File.Exists(htmlPath))
                {
                    Console.WriteLine("Error: HTML file was not created.");
                    return;
                }

                string htmlContent;
                try
                {
                    htmlContent = File.ReadAllText(htmlPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error reading HTML file: {ex.Message}");
                    return;
                }

                // Use a regular expression to find all opening <td> tags
                var tdMatches = Regex.Matches(htmlContent, @"<td\b[^>]*>", RegexOptions.IgnoreCase);
                if (tdMatches.Count == 0)
                {
                    Console.WriteLine("No <td> elements were found in the generated HTML.");
                    return;
                }

                bool allCellsHaveAttribute = true;
                int missingCount = 0;

                foreach (Match match in tdMatches)
                {
                    string tdTag = match.Value;
                    // Check for the presence of the "data-cell" attribute (case‑insensitive)
                    if (!Regex.IsMatch(tdTag, @"\bdata-cell\s*=", RegexOptions.IgnoreCase))
                    {
                        allCellsHaveAttribute = false;
                        missingCount++;

                        // Extract inner text for debugging (simple approach)
                        int startIndex = match.Index + match.Length;
                        int endIndex = htmlContent.IndexOf("</td>", startIndex, StringComparison.OrdinalIgnoreCase);
                        string innerText = endIndex > startIndex
                            ? htmlContent.Substring(startIndex, endIndex - startIndex).Trim()
                            : string.Empty;

                        Console.WriteLine($"Missing data-cell attribute in <td> with content: \"{innerText}\"");
                    }
                }

                // ------------------------------------------------------------
                // 4. Report the verification result
                // ------------------------------------------------------------
                if (allCellsHaveAttribute)
                {
                    Console.WriteLine("Success: Every <td> element contains a data-cell attribute.");
                }
                else
                {
                    Console.WriteLine($"Verification completed. {missingCount} out of {tdMatches.Count} <td> elements are missing the data-cell attribute.");
                }

                // Optional: Clean up temporary files (uncomment if you want automatic deletion)
                // if (File.Exists(workbookPath)) File.Delete(workbookPath);
                // if (File.Exists(htmlPath)) File.Delete(htmlPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
