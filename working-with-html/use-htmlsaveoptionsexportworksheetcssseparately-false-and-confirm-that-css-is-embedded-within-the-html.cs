// Title: Embedding worksheet CSS directly into a single HTML file using Aspose.Cells HtmlSaveOptions in C#
// Common Searches: Aspose.Cells C# save workbook as HTML with embedded CSS | set ExportWorksheetCSSSeparately false to embed CSS in generated HTML | verify that CSS is inside a <style> tag after saving workbook to HTML with Aspose.Cells | how to produce single‑file HTML output with CSS and images Base64 using Aspose.Cells | C# example for embedding worksheet CSS in HTML via HtmlSaveOptions
// Tags: HtmlSaveOptions ExportWorksheetCSSSeparately false | embed worksheet CSS in HTML Aspose.Cells | single-file HTML export with base64 images C# | verify embedded CSS style tag Aspose.Cells | C# workbook to HTML with inline CSS

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlCssDemo
{
    // The sample creates a workbook, configures HtmlSaveOptions with ExportWorksheetCSSSeparately set to false (and optional Base64 image embedding), saves the workbook as a single HTML file, reads the output, and confirms that a <style> tag is present while no external <link> tag exists, demonstrating that CSS is embedded directly within the HTML.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output HTML file
            string outputHtmlPath = "WorkbookWithEmbeddedCss.html";

            // 1. Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Products";

            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Price");
            sheet.Cells["A2"].PutValue("Apple");
            sheet.Cells["B2"].PutValue(1.20);
            sheet.Cells["A3"].PutValue("Banana");
            sheet.Cells["B3"].PutValue(0.80);
            sheet.Cells["A4"].PutValue("Cherry");
            sheet.Cells["B4"].PutValue(2.50);

            // 2. Configure HtmlSaveOptions
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Ensure CSS is embedded inside the HTML file
                ExportWorksheetCSSSeparately = false,

                // Optional: embed images as Base64 to keep everything in one file
                ExportImagesAsBase64 = true,

                // Keep gridlines for visual verification (not required for CSS test)
                ExportGridLines = true
            };

            // 3. Save the workbook as HTML
            workbook.Save(outputHtmlPath, htmlOptions);
            Console.WriteLine($"Workbook saved to '{outputHtmlPath}' with ExportWorksheetCSSSeparately = false.");

            // 4. Verify that CSS is embedded by reading the generated HTML
            string htmlContent = File.ReadAllText(outputHtmlPath);

            bool containsStyleTag = htmlContent.IndexOf("<style", StringComparison.OrdinalIgnoreCase) >= 0;
            bool containsLinkTag = htmlContent.IndexOf("<link", StringComparison.OrdinalIgnoreCase) >= 0;

            Console.WriteLine();
            Console.WriteLine("Verification Results:");
            Console.WriteLine($"- <style> tag present: {(containsStyleTag ? "YES" : "NO")}");
            Console.WriteLine($"- <link> tag (external CSS) present: {(containsLinkTag ? "YES" : "NO")}");

            if (containsStyleTag && !containsLinkTag)
            {
                Console.WriteLine("SUCCESS: CSS is embedded within the HTML as expected.");
            }
            else
            {
                Console.WriteLine("FAILURE: CSS is not embedded as expected. Check the ExportWorksheetCSSSeparately setting.");
            }

            // Keep console window open when run outside of an IDE
            Console.WriteLine();
            Console.WriteLine("Press any key to exit...");
            Console.ReadKey();
        }
    }
}
