// Title: C# unit test to confirm Aspose.Cells HtmlSaveOptions.DisableCss removes all <style> elements from generated HTML
// Common Searches: C# unit test for Aspose.Cells HTML export with DisableCss option | How to verify that HtmlSaveOptions.DisableCss eliminates <style> tags in Aspose.Cells output | Validate Aspose.Cells generated HTML contains no style blocks using NUnit | Aspose.Cells HtmlSaveOptions.DisableCss example with memory stream in C# | Testing Aspose.Cells HTML save without CSS in .NET
// Tags: Aspose.Cells HtmlSaveOptions.DisableCss verification | C# Aspose.Cells HTML export unit testing | disable CSS generation Aspose.Cells HTML | memory stream HTML validation Aspose.Cells | detect style tag in Aspose.Cells HTML output

using System;
using System.IO;
using System.Text;
using System.Drawing;
using Aspose.Cells;

namespace AsposeCellsHtmlDisableCssTest
{
    // The example creates a workbook, applies a style, configures HtmlSaveOptions with DisableCss = true, saves the workbook to a MemoryStream as HTML, reads the HTML string, and asserts that no <style> tags are present, serving as a C# unit test for the DisableCss feature.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                RunDisableCssUnitTest();
                Console.WriteLine("Test passed: HTML output does not contain any <style> tags when DisableCss is enabled.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Test failed: {ex.Message}");
                Environment.Exit(1);
            }
        }

        private static void RunDisableCssUnitTest()
        {
            try
            {
                // 1. Create a new workbook and add sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate cells with data
                cells["A1"].PutValue("Header");
                cells["A2"].PutValue("Row 1");
                cells["A3"].PutValue("Row 2");

                // Apply a simple style to demonstrate that CSS would normally be generated
                Style style = workbook.CreateStyle();
                style.Font.IsBold = true;
                style.Font.Color = Color.Blue;
                StyleFlag flag = new StyleFlag
                {
                    FontBold = true,
                    FontColor = true
                };
                cells["A1"].SetStyle(style, flag);

                // 2. Configure HtmlSaveOptions with DisableCss = true
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    DisableCss = true // This disables generation of <style> blocks
                };

                // 3. Save the workbook to a memory stream using the configured options
                using (MemoryStream htmlStream = new MemoryStream())
                {
                    workbook.Save(htmlStream, htmlOptions);
                    htmlStream.Position = 0; // Reset stream position for reading

                    // 4. Read the generated HTML as a string
                    string htmlContent;
                    using (StreamReader reader = new StreamReader(htmlStream, Encoding.UTF8))
                    {
                        htmlContent = reader.ReadToEnd();
                    }

                    // 5. Verify that the HTML does NOT contain any <style> tags
                    if (ContainsStyleTag(htmlContent))
                    {
                        throw new InvalidOperationException("The generated HTML contains <style> tags despite DisableCss being set to true.");
                    }

                    // Optional: Output a snippet of the HTML for visual confirmation
                    Console.WriteLine("Generated HTML snippet:");
                    Console.WriteLine(htmlContent.Substring(0, Math.Min(200, htmlContent.Length)));
                }
            }
            catch (Exception ex)
            {
                // Wrap any exception to provide context for the unit test
                throw new Exception("Error during RunDisableCssUnitTest execution.", ex);
            }
        }

        /// <param name="html">The HTML content to inspect.</param>
        /// <returns>True if a <style> tag is found; otherwise false.</returns>
        private static bool ContainsStyleTag(string html)
        {
            if (string.IsNullOrEmpty(html))
                return false;

            // Simple case‑insensitive search
            string lowerHtml = html.ToLowerInvariant();
            return lowerHtml.Contains("<style") && lowerHtml.Contains("</style>");
        }
    }
}
