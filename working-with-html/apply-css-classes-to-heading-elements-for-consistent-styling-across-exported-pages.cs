// Title: Apply a custom CSS class to heading tags in HTML exported from an Excel workbook using Aspose.Cells for .NET
// Common Searches: C# add CSS class to <h1> tags after exporting Excel to HTML with Aspose.Cells | how to inject an external stylesheet into Aspose.Cells generated HTML | post‑process Aspose.Cells HTML output to style headings with a custom class | use regex in C# to add class attribute to heading elements in exported HTML | export Excel worksheet as HTML with headings and apply custom CSS using Aspose.Cells
// Tags: Aspose.Cells HTML heading styling | C# regex add class to h tags | link external CSS in Aspose.Cells HTML | post‑process exported workbook HTML | ExportHeadings option custom CSS

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace ApplyCssToHeadings
{
    // The example creates a workbook, formats a title cell as a heading, exports the worksheet to HTML with headings enabled, then reads the generated HTML, uses regular expressions to add a "custom-heading" CSS class to any <h1>-<h6> tags lacking a class attribute, writes a separate CSS file defining the class style, inserts a <link> element for the stylesheet into the HTML head, and saves the modified HTML.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a sample workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Add a title that will become a heading after export
                cells["A1"].PutValue("Quarterly Sales Report");
                // Apply formatting to make it look like a heading in Excel
                Style headingStyle = workbook.CreateStyle();
                headingStyle.Font.IsBold = true;
                headingStyle.Font.Size = 16;
                headingStyle.HorizontalAlignment = TextAlignmentType.Center;
                cells["A1"].SetStyle(headingStyle);
                // Merge cells for the title
                sheet.Cells.Merge(0, 0, 1, 5);

                // Add column headers
                cells["A2"].PutValue("Region");
                cells["B2"].PutValue("Q1");
                cells["C2"].PutValue("Q2");
                cells["D2"].PutValue("Q3");
                cells["E2"].PutValue("Q4");

                // Sample data rows
                string[] regions = { "North", "South", "East", "West" };
                Random rnd = new Random();
                for (int i = 0; i < regions.Length; i++)
                {
                    int row = i + 3;
                    cells[$"A{row}"].PutValue(regions[i]);
                    for (int col = 1; col <= 4; col++)
                    {
                        cells[row - 1, col].PutValue(rnd.Next(5000, 20000));
                    }
                }

                // -----------------------------------------------------------------
                // 2. Export workbook to HTML
                // -----------------------------------------------------------------
                string outputHtmlPath = "Report.html";
                string outputCssPath = "Report.css";

                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export only the active worksheet (the one we prepared)
                    ExportActiveWorksheetOnly = true,
                    // Keep CSS in the same file for simplicity; we will extract it later
                    ExportWorksheetCSSSeparately = false,
                    // Export images as Base64 to avoid external files
                    ExportImagesAsBase64 = true,
                    // Export headings as <h1>, <h2>, etc.
                    ExportHeadings = true
                };

                // Save the workbook as HTML
                workbook.Save(outputHtmlPath, htmlOptions);
                Console.WriteLine($"Initial HTML exported to: {outputHtmlPath}");

                // -----------------------------------------------------------------
                // 3. Post‑process the HTML to inject a custom CSS class into heading tags
                // -----------------------------------------------------------------
                if (!File.Exists(outputHtmlPath))
                {
                    Console.WriteLine($"Error: HTML file '{outputHtmlPath}' was not created.");
                    return;
                }

                string htmlContent = File.ReadAllText(outputHtmlPath, Encoding.UTF8);

                const string headingCssClass = "custom-heading";

                // Add the custom class to all heading tags that do not already have a class attribute
                for (int level = 1; level <= 6; level++)
                {
                    string pattern = $@"<(h{level})(\s*)(?![^>]*\bclass=)";
                    string replacement = $"<$1 class=\"{headingCssClass}\"$2";
                    htmlContent = Regex.Replace(htmlContent, pattern, replacement, RegexOptions.IgnoreCase);
                }

                // -----------------------------------------------------------------
                // 4. Create a CSS file that defines the visual style for the custom class
                // -----------------------------------------------------------------
                string cssContent = $@"
.{headingCssClass} {{
    color: #2E86C1;               /* Deep blue */
    font-family: 'Segoe UI', Arial, sans-serif;
    margin-top: 20px;
    margin-bottom: 10px;
    text-align: center;
}}
";

                // Write the CSS file
                File.WriteAllText(outputCssPath, cssContent.Trim(), Encoding.UTF8);
                Console.WriteLine($"Custom CSS written to: {outputCssPath}");

                // -----------------------------------------------------------------
                // 5. Insert a <link> reference to the external CSS file into the HTML head
                // -----------------------------------------------------------------
                string linkTag = $@"<link rel=""stylesheet"" type=""text/css"" href=""{Path.GetFileName(outputCssPath)}"" />";
                if (htmlContent.Contains("</head>", StringComparison.OrdinalIgnoreCase))
                {
                    htmlContent = Regex.Replace(htmlContent,
                                                @"</head>",
                                                $"{linkTag}\n</head>",
                                                RegexOptions.IgnoreCase);
                }
                else
                {
                    // Fallback: prepend the link at the very start
                    htmlContent = linkTag + "\n" + htmlContent;
                }

                // -----------------------------------------------------------------
                // 6. Save the modified HTML back to disk
                // -----------------------------------------------------------------
                File.WriteAllText(outputHtmlPath, htmlContent, Encoding.UTF8);
                Console.WriteLine($"Modified HTML with custom heading class saved to: {outputHtmlPath}");

                // -----------------------------------------------------------------
                // 7. Inform the user
                // -----------------------------------------------------------------
                Console.WriteLine("Process completed. Open the HTML file in a browser to see the styled headings.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
