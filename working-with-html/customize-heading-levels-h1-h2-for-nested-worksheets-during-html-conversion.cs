// Title: Generate a single HTML document from an Excel workbook with hierarchical h1‑h6 headings derived from worksheet names using Aspose.Cells for .NET
// Common Searches: how to export each worksheet to HTML with custom heading levels using Aspose.Cells C# | combine multiple Excel sheets into one HTML file and set h1 h2 tags based on sheet name Aspose.Cells | Aspose.Cells .NET export workbook to single HTML with dynamic heading tags | C# merge worksheet HTML outputs while preserving CSS with Aspose.Cells | determine heading level from worksheet name during Excel to HTML conversion Aspose.Cells
// Tags: HtmlSaveOptions ExportActiveWorksheetOnly Aspose.Cells | merge worksheet HTML outputs into one file C# | dynamic heading level based on sheet name Aspose.Cells | extract head and body sections from worksheet HTML Aspose.Cells | single HTML document from Excel workbook Aspose.Cells

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The C# program loads an Excel workbook, iterates through its worksheets, and saves each sheet individually to HTML using HtmlSaveOptions with ExportActiveWorksheetOnly. It captures the <head> from the first sheet, extracts the <body> from each, calculates a heading level (1‑6) from the sheet name by counting dot separators, inserts the appropriate <hN> tag, and concatenates all bodies. Finally, it assembles a complete HTML document with the combined head and body sections and writes it to the specified output file.
class Program
{
    private static int GetHeadingLevel(string sheetName)
    {
        if (string.IsNullOrEmpty(sheetName))
            return 1;

        int level = sheetName.Split('.').Length;
        if (level < 1) level = 1;
        if (level > 6) level = 6;
        return level;
    }

    /// <summary>
    /// Extracts the content inside the <body> tag from a full HTML document.
    /// If no body tag is found, returns the original string.
    /// </summary>
    private static string ExtractBodyContent(string html)
    {
        var bodyMatch = Regex.Match(html, @"<body[^>]*>(.*?)</body>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
        return bodyMatch.Success ? bodyMatch.Groups[1].Value : html;
    }

    /// <summary>
    /// Extracts the <head> section (including <style> and <link> tags) from the first worksheet's HTML.
    /// This head will be reused for the combined document.
    /// </summary>
    private static string ExtractHeadContent(string html)
    {
        var headMatch = Regex.Match(html, @"<head[^>]*>(.*?)</head>", RegexOptions.Singleline | RegexOptions.IgnoreCase);
        return headMatch.Success ? headMatch.Groups[1].Value : string.Empty;
    }

    static void Main(string[] args)
    {
        // Expect two arguments: input workbook path and output HTML path.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbook.xlsx> <outputHtml.html>");
            return;
        }

        string inputPath = args[0];
        string outputPath = args[1];

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);
            WorksheetCollection sheets = workbook.Worksheets;

            // Prepare a StringBuilder for the final HTML.
            StringBuilder finalHtml = new StringBuilder();

            // We'll store the head content from the first sheet (styles, meta, etc.).
            string combinedHead = string.Empty;
            bool headCaptured = false;

            // Iterate through each worksheet, export it individually, and wrap with custom heading.
            for (int i = 0; i < sheets.Count; i++)
            {
                Worksheet sheet = sheets[i];
                string sheetName = sheet.Name;

                // Configure HTML save options to export only the active worksheet.
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    // Keep the default CSS (we will reuse it from the first sheet).
                    ExportWorksheetCSSSeparately = false,
                    // Optional: make the HTML more compact.
                    ExportImagesAsBase64 = true
                };

                // Save the active worksheet to a memory stream.
                using (MemoryStream ms = new MemoryStream())
                {
                    // Activate the current sheet.
                    workbook.Worksheets.ActiveSheetIndex = i;
                    workbook.Save(ms, htmlOptions);
                    ms.Position = 0;
                    string sheetHtml = new StreamReader(ms).ReadToEnd();

                    // Capture the <head> from the first sheet only.
                    if (!headCaptured)
                    {
                        combinedHead = ExtractHeadContent(sheetHtml);
                        headCaptured = true;
                    }

                    // Extract the body content (the actual table).
                    string bodyContent = ExtractBodyContent(sheetHtml);

                    // Determine heading level.
                    int headingLevel = GetHeadingLevel(sheetName);
                    string headingTag = $"h{headingLevel}";

                    // Append heading and body to final HTML.
                    finalHtml.AppendLine($"<{headingTag}>{System.Web.HttpUtility.HtmlEncode(sheetName)}</{headingTag}>");
                    finalHtml.AppendLine(bodyContent);
                }
            }

            // Assemble the complete HTML document.
            StringBuilder fullDocument = new StringBuilder();
            fullDocument.AppendLine("<!DOCTYPE html>");
            fullDocument.AppendLine("<html>");
            fullDocument.AppendLine("<head>");
            fullDocument.AppendLine(combinedHead);
            fullDocument.AppendLine("</head>");
            fullDocument.AppendLine("<body>");
            fullDocument.AppendLine(finalHtml.ToString());
            fullDocument.AppendLine("</body>");
            fullDocument.AppendLine("</html>");

            // Write the combined HTML to the output file.
            File.WriteAllText(outputPath, fullDocument.ToString(), Encoding.UTF8);
            Console.WriteLine($"Successfully generated HTML with custom heading levels at \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}
