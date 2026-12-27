using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsDisableCssTest
{
    // Test class containing the HTML export verification
    public class HtmlExportTests
    {
        public void ExportHtml_WithDisableCss_ShouldNotContainStyleTags()
        {
            try
            {
                // Create a new workbook and add styled content
                var workbook = new Workbook();
                var worksheet = workbook.Worksheets[0];
                var cells = worksheet.Cells;

                // Populate cells with data
                cells["A1"].PutValue("Header");
                cells["A2"].PutValue("Data 1");
                cells["A3"].PutValue("Data 2");

                // Apply a simple style to provoke CSS generation when not disabled
                var style = workbook.CreateStyle();
                style.Font.Color = Color.Red;
                style.Font.IsBold = true;
                var styleFlag = new StyleFlag { FontColor = true, FontBold = true };
                cells["A1"].SetStyle(style, styleFlag);

                // Configure HTML save options with DisableCss = true
                var htmlOptions = new HtmlSaveOptions
                {
                    DisableCss = true,
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true
                };

                // Save to a memory stream and read the generated HTML
                using (var ms = new MemoryStream())
                {
                    workbook.Save(ms, htmlOptions);
                    ms.Position = 0;

                    string htmlContent;
                    using (var reader = new StreamReader(ms, Encoding.UTF8))
                    {
                        htmlContent = reader.ReadToEnd();
                    }

                    // Output the generated HTML (optional)
                    Console.WriteLine("Generated HTML:");
                    Console.WriteLine(htmlContent);

                    // Assert that no <style> tags are present (case‑insensitive)
                    bool containsStyleTag = Regex.IsMatch(htmlContent, @"<\s*style\b", RegexOptions.IgnoreCase);
                    if (containsStyleTag)
                    {
                        throw new Exception("HTML output should not contain any <style> tags when DisableCss is true.");
                    }

                    Console.WriteLine("Test passed: No <style> tags found.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
            }
        }
    }

    // Entry point to run the test from a console application
    public class Program
    {
        public static int Main(string[] args)
        {
            try
            {
                var test = new HtmlExportTests();
                test.ExportHtml_WithDisableCss_ShouldNotContainStyleTags();
                return 0;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                return 1;
            }
        }
    }
}