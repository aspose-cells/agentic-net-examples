// Title: Export Excel workbook to HTML with built‑in and custom document properties as <meta> tags using Aspose.Cells for .NET
// Common Searches: how to include custom document properties as meta tags when saving Excel to HTML with Aspose.Cells C# | Aspose.Cells export only active worksheet to HTML and add title and author meta tags | C# generate HTML <meta> elements from Excel built‑in document properties using Aspose.Cells | inject custom <meta> tags into the head section of HTML produced by Aspose.Cells .NET | escape special characters in metadata values for HTML output with Aspose.Cells C#
// Tags: Aspose.Cells HTML export with document metadata | convert Excel built‑in properties to HTML meta tags | add custom document properties to HTML head using Aspose.Cells | HtmlSaveOptions ExportActiveWorksheetOnly usage | HTML escaping for Excel property values in C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace ExportExcelToHtmlWithMetadata
{
    // The example creates a workbook, sets built‑in properties (Title, Author, Subject, Keywords) and custom properties, builds escaped HTML <meta> tags from them, saves the workbook as HTML with HtmlSaveOptions (exporting only the active worksheet), and then injects the generated meta tags into the <head> section of the resulting file.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputHtmlPath = "ExportedWithMetadata.html";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(120);
                sheet.Cells["A3"].PutValue("Bananas");
                sheet.Cells["B3"].PutValue(85);

                // ------------------------------------------------------------
                // 2. Set built‑in document properties (metadata)
                // ------------------------------------------------------------
                workbook.BuiltInDocumentProperties.Title = "Quarterly Sales Report";
                workbook.BuiltInDocumentProperties.Author = "Jane Smith";
                workbook.BuiltInDocumentProperties.Subject = "Sales Data";
                workbook.BuiltInDocumentProperties.Keywords = "sales,quarterly,report";

                // ------------------------------------------------------------
                // 3. Add custom document properties
                // ------------------------------------------------------------
                workbook.CustomDocumentProperties.Add("Project", "Alpha");
                workbook.CustomDocumentProperties.Add("ReviewedBy", "John Doe");
                workbook.CustomDocumentProperties.Add("Confidential", true);

                // ------------------------------------------------------------
                // 4. Build HTML <meta> tags from the properties
                // ------------------------------------------------------------
                List<string> metaTags = new List<string>();

                // Built‑in properties
                if (!string.IsNullOrEmpty(workbook.BuiltInDocumentProperties.Title))
                    metaTags.Add($"<meta name=\"title\" content=\"{EscapeHtml(workbook.BuiltInDocumentProperties.Title)}\"/>");
                if (!string.IsNullOrEmpty(workbook.BuiltInDocumentProperties.Author))
                    metaTags.Add($"<meta name=\"author\" content=\"{EscapeHtml(workbook.BuiltInDocumentProperties.Author)}\"/>");
                if (!string.IsNullOrEmpty(workbook.BuiltInDocumentProperties.Subject))
                    metaTags.Add($"<meta name=\"subject\" content=\"{EscapeHtml(workbook.BuiltInDocumentProperties.Subject)}\"/>");
                if (!string.IsNullOrEmpty(workbook.BuiltInDocumentProperties.Keywords))
                    metaTags.Add($"<meta name=\"keywords\" content=\"{EscapeHtml(workbook.BuiltInDocumentProperties.Keywords)}\"/>");

                // Custom properties (use var to avoid type‑specific compile issues)
                foreach (var prop in workbook.CustomDocumentProperties)
                {
                    string name = prop.Name ?? string.Empty;
                    string value = prop.Value?.ToString() ?? string.Empty;
                    metaTags.Add($"<meta name=\"{EscapeHtml(name)}\" content=\"{EscapeHtml(value)}\"/>");
                }

                // ------------------------------------------------------------
                // 5. Configure HTML save options
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true
                };

                // ------------------------------------------------------------
                // 6. Save the workbook as HTML
                // ------------------------------------------------------------
                workbook.Save(outputHtmlPath, htmlOptions);

                // ------------------------------------------------------------
                // 7. Inject the generated meta tags into the <head> section
                // ------------------------------------------------------------
                if (File.Exists(outputHtmlPath))
                {
                    string[] lines = File.ReadAllLines(outputHtmlPath);
                    using (StreamWriter writer = new StreamWriter(outputHtmlPath, false))
                    {
                        bool headFound = false;
                        foreach (string line in lines)
                        {
                            writer.WriteLine(line);
                            if (!headFound && line.IndexOf("<head>", StringComparison.OrdinalIgnoreCase) >= 0)
                            {
                                // Insert meta tags right after the opening <head> tag
                                foreach (string meta in metaTags)
                                {
                                    writer.WriteLine("    " + meta);
                                }
                                headFound = true;
                            }
                        }
                    }
                }

                Console.WriteLine($"Workbook successfully exported to HTML with metadata at: {outputHtmlPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static string EscapeHtml(string input)
        {
            if (string.IsNullOrEmpty(input))
                return string.Empty;

            return input
                .Replace("&", "&amp;")
                .Replace("\"", "&quot;")
                .Replace("<", "&lt;")
                .Replace(">", "&gt;");
        }
    }
}
