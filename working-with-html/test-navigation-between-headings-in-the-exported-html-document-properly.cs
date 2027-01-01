// Title: Create an HTML report with a Table of Contents and internal heading links using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export worksheet to HTML with clickable table of contents | How to add internal hyperlinks to headings in HTML saved from an Excel workbook using Aspose.Cells | Verify anchor IDs for section headings in Aspose.Cells HTML output with regex | Aspose.Cells HtmlSaveOptions to generate navigation links between sections | Generate HTML report with section navigation from Excel using Aspose.Cells .NET
// Tags: Aspose.Cells internal hyperlink anchors in HTML | C# table of contents generation for HTML report | HtmlSaveOptions grid lines and presentation preference | regex validation of HTML navigation links C# | export single worksheet to HTML Aspose.Cells

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example creates a workbook, adds a title and a Table of Contents with internal hyperlinks to section headings, defines two sections with sample data, configures HtmlSaveOptions for presentation‑friendly output, grid lines, and exporting only the active worksheet, saves the workbook as HTML, then reads the generated file and uses regular expressions to confirm that anchors for the headings (A7, A12) and the corresponding TOC links are correctly present.
class Program
{
    static void Main()
    {
        // Define paths
        string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "HtmlExportDemo");
        Directory.CreateDirectory(outputDir);
        string htmlPath = Path.Combine(outputDir, "Report.html");

        try
        {
            // 1. Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // 2. Add a title
            cells["A1"].PutValue("Sample Report");
            Style titleStyle = workbook.CreateStyle();
            titleStyle.Font.IsBold = true;
            titleStyle.Font.Size = 16;
            cells["A1"].SetStyle(titleStyle);

            // 3. Add a Table of Contents (TOC) with hyperlinks to headings
            cells["A3"].PutValue("Table of Contents");
            Style tocHeaderStyle = workbook.CreateStyle();
            tocHeaderStyle.Font.IsBold = true;
            tocHeaderStyle.Font.Size = 12;
            cells["A3"].SetStyle(tocHeaderStyle);

            // TOC entry for Section 1
            cells["A4"].PutValue("Go to Section 1");
            // Internal hyperlink to cell A7 where Section 1 heading will be placed
            sheet.Hyperlinks.Add(3, 0, 1, 1, "Sheet1!A7");

            // TOC entry for Section 2
            cells["A5"].PutValue("Go to Section 2");
            // Internal hyperlink to cell A12 where Section 2 heading will be placed
            sheet.Hyperlinks.Add(4, 0, 1, 1, "Sheet1!A12");

            // 4. Add Section 1 heading
            cells["A7"].PutValue("Section 1");
            Style headingStyle = workbook.CreateStyle();
            headingStyle.Font.IsBold = true;
            headingStyle.Font.Size = 14;
            cells["A7"].SetStyle(headingStyle);

            // Some dummy data under Section 1
            cells["A8"].PutValue("Data for section 1");
            cells["B8"].PutValue(123);

            // 5. Add Section 2 heading
            cells["A12"].PutValue("Section 2");
            cells["A12"].SetStyle(headingStyle);

            // Some dummy data under Section 2
            cells["A13"].PutValue("Data for section 2");
            cells["B13"].PutValue(456);

            // 6. Configure HTML save options
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                PresentationPreference = true,          // More presentation‑friendly output
                ExportGridLines = true,                 // Show grid lines
                ExportActiveWorksheetOnly = true        // Export only the first worksheet
            };

            // 7. Save the workbook as HTML
            workbook.Save(htmlPath, htmlOptions);
            Console.WriteLine($"HTML report saved to: {htmlPath}");

            // 8. Verify navigation anchors and hyperlinks in the generated HTML
            if (File.Exists(htmlPath))
            {
                string htmlContent = File.ReadAllText(htmlPath);

                // Check for anchors corresponding to heading cells
                bool hasSection1Anchor = Regex.IsMatch(htmlContent, @"\b(id|name)\s*=\s*[""']A7[""']", RegexOptions.IgnoreCase);
                bool hasSection2Anchor = Regex.IsMatch(htmlContent, @"\b(id|name)\s*=\s*[""']A12[""']", RegexOptions.IgnoreCase);

                // Verify that the TOC hyperlinks point to those anchors
                bool tocLinkToSection1 = Regex.IsMatch(htmlContent, @"<a[^>]*href\s*=\s*[""']#?A7[""'][^>]*>Go to Section 1</a>", RegexOptions.IgnoreCase);
                bool tocLinkToSection2 = Regex.IsMatch(htmlContent, @"<a[^>]*href\s*=\s*[""']#?A12[""'][^>]*>Go to Section 2</a>", RegexOptions.IgnoreCase);

                Console.WriteLine("\n--- Navigation Verification Results ---");
                Console.WriteLine($"Section 1 anchor present: {hasSection1Anchor}");
                Console.WriteLine($"Section 2 anchor present: {hasSection2Anchor}");
                Console.WriteLine($"TOC link to Section 1 correct: {tocLinkToSection1}");
                Console.WriteLine($"TOC link to Section 2 correct: {tocLinkToSection2}");

                if (hasSection1Anchor && hasSection2Anchor && tocLinkToSection1 && tocLinkToSection2)
                {
                    Console.WriteLine("\nNavigation between headings is working as expected.");
                }
                else
                {
                    Console.WriteLine("\nNavigation verification failed. Check the generated HTML for missing anchors or incorrect links.");
                }
            }
            else
            {
                Console.WriteLine("HTML file was not created.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during the HTML export or verification process:");
            Console.WriteLine(ex.Message);
        }
    }
}
