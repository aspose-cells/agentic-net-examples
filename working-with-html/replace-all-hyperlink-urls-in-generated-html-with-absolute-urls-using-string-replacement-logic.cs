// Title: How to replace relative hyperlink URLs with absolute URLs in HTML generated from an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert relative href links to absolute URLs after saving workbook as HTML | C# replace Excel hyperlink URLs with base domain in generated HTML using regex | Make all hyperlinks absolute in HTML output from Aspose.Cells workbook | Add base URL to relative links in Aspose.Cells HTMLSaveOptions result | Transform relative href attributes to absolute URLs in .NET Aspose.Cells HTML export
// Tags: Aspose.Cells HTML hyperlink conversion | C# replace relative href with base URL | regex href replacement Aspose.Cells | Excel to HTML absolute link generation | HtmlSaveOptions base URL prepend

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace AsposeCellsHyperlinkAbsoluteUrl
{
    // The example loads an Excel file with Aspose.Cells, saves it as UTF‑8 HTML, then uses a regular expression to locate href attributes and prepends a specified base URL to any relative links, producing an output HTML file where all hyperlinks are absolute while preserving existing absolute, mailto, and fragment links.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputExcelPath = "input.xlsx";
            string outputHtmlPath = "output.html";

            // Base URL to prepend to relative hyperlinks
            string baseUrl = "https://mydomain.com";

            try
            {
                // Verify input file exists
                if (!File.Exists(inputExcelPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputExcelPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Prepare HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
                // Ensure the generated HTML is UTF‑8 encoded
                htmlOptions.Encoding = Encoding.UTF8;

                // Save workbook to a memory stream to obtain the HTML as a string
                using (MemoryStream htmlStream = new MemoryStream())
                {
                    workbook.Save(htmlStream, htmlOptions);
                    htmlStream.Position = 0;
                    string htmlContent = Encoding.UTF8.GetString(htmlStream.ToArray());

                    // Replace relative hyperlink URLs with absolute URLs
                    string updatedHtml = ReplaceHyperlinkUrls(htmlContent, baseUrl);

                    // Write the updated HTML to the output file
                    File.WriteAllText(outputHtmlPath, updatedHtml, Encoding.UTF8);
                }

                Console.WriteLine($"HTML successfully generated and saved to \"{outputHtmlPath}\".");
                Console.WriteLine("All hyperlink URLs have been converted to absolute URLs.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="html">Original HTML content.</param>
        /// <param name="baseUrl">Base URL to prepend to relative links (e.g., https://example.com).</param>
        /// <returns>HTML with updated hyperlink URLs.</returns>
        private static string ReplaceHyperlinkUrls(string html, string baseUrl)
        {
            if (string.IsNullOrEmpty(html))
                return html;

            // Ensure baseUrl ends without a trailing slash for consistent concatenation
            string normalizedBase = baseUrl.TrimEnd('/');

            // Regex to find href attributes – captures the URL inside the quotes
            string pattern = @"href\s*=\s*""([^""]*)""";
            return Regex.Replace(html, pattern, match =>
            {
                string originalUrl = match.Groups[1].Value;

                // Determine if the URL is already absolute or a fragment/mailto link
                bool isAbsolute = originalUrl.StartsWith("http://", StringComparison.OrdinalIgnoreCase) ||
                                  originalUrl.StartsWith("https://", StringComparison.OrdinalIgnoreCase) ||
                                  originalUrl.StartsWith("mailto:", StringComparison.OrdinalIgnoreCase) ||
                                  originalUrl.StartsWith("#");

                if (isAbsolute)
                {
                    // Return the original match unchanged
                    return match.Value;
                }

                // Build absolute URL
                string absoluteUrl = $"{normalizedBase}/{originalUrl.TrimStart('/')}";
                return $"href=\"{absoluteUrl}\"";
            }, RegexOptions.IgnoreCase);
        }
    }
}
