// Title: How to remove extra whitespace after <br> tags in HTML output from Aspose.Cells using C#
// Common Searches: c# remove whitespace after <br> in Aspose.Cells generated HTML | regex to trim spaces following <br> tags in HTML saved from Aspose.Cells workbook | Aspose.Cells HTML export eliminate blank spaces after line break tags | clean up extra spaces after <br> when saving workbook to HTML with Aspose.Cells | how to eliminate trailing spaces after <br> in HTML output using Aspose.Cells C# API
// Tags: Aspose.Cells HTML whitespace removal | C# regex clean HTML line break spaces | Aspose.Cells SaveFormat.Html whitespace issue | remove trailing spaces after br tag C# | clean Aspose.Cells generated HTML

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using System.Drawing;

// The example creates a workbook, adds multiline text, applies styling, and saves the sheet as HTML with Aspose.Cells. After saving to a memory stream, it reads the HTML and uses a case‑insensitive regular expression to replace any whitespace that follows <br> tags, then writes the cleaned HTML to a file.
class Program
{
    static void Main()
    {
        const string outputHtmlPath = "Result.html";

        try
        {
            // 1. Create a workbook and add data with line breaks.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            string multiLineText = "First line\nSecond line\nThird line";
            cells["A1"].PutValue(multiLineText);

            // Apply a simple style.
            Style style = workbook.CreateStyle();
            style.Font.Size = 12;
            style.Font.Color = Color.DarkBlue;
            cells["A1"].SetStyle(style);

            // 2. Configure HTML save options.
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                ExportHiddenWorksheet = false,
                ExportActiveWorksheetOnly = true
                // ExportColumnHeaders and ExportRowHeaders are not available in the current API version.
            };

            // 3. Save to a memory stream, then clean up the HTML.
            using (MemoryStream htmlStream = new MemoryStream())
            {
                workbook.Save(htmlStream, htmlOptions);
                htmlStream.Position = 0;

                string rawHtml;
                using (StreamReader reader = new StreamReader(htmlStream, Encoding.UTF8))
                {
                    rawHtml = reader.ReadToEnd();
                }

                // Remove whitespace directly after <br> tags.
                string cleanedHtml = Regex.Replace(
                    rawHtml,
                    @"<br>\s+",
                    "<br>",
                    RegexOptions.IgnoreCase);

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputHtmlPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // 4. Write the cleaned HTML to the file.
                File.WriteAllText(outputHtmlPath, cleanedHtml, Encoding.UTF8);
            }

            Console.WriteLine($"HTML file generated at: {Path.GetFullPath(outputHtmlPath)}");
            Console.WriteLine("All unnecessary spaces after <br> tags have been removed.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
