// Title: Export an Excel workbook to a single HTML file with each worksheet name rendered as an H1 heading using Aspose.Cells for .NET
// Common Searches: c# convert multi‑sheet Excel workbook to one HTML document and keep sheet names as headings with Aspose.Cells | asp.net export each worksheet as html fragment and combine with h1 titles using Aspose.Cells | how to use HtmlSaveOptions ExportActiveWorksheetOnly to generate html per worksheet in C# | extract inner body HTML from Aspose.Cells generated file before merging sheets | save Excel workbook as UTF‑8 HTML with worksheet titles as top‑level headings in C#
// Tags: Aspose.Cells export workbook to single html | add worksheet name as h1 heading html Aspose.Cells | HtmlSaveOptions ExportActiveWorksheetOnly C# | combine worksheet html fragments Aspose.Cells | extract body content from generated html C#

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using System.Net;

// The C# program loads an Excel file, iterates through all worksheets, saves each active sheet to a memory stream with HtmlSaveOptions (ExportActiveWorksheetOnly = true, ExportHeadings = false, ExportImagesAsBase64 = true), extracts the inner <body> HTML, prefixes it with an <h1> containing the sheet name, and concatenates the results into one UTF‑8 HTML document.
class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input_excel_file> <output_html_file>");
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
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Prepare a StringBuilder for the combined HTML output
            StringBuilder finalHtml = new StringBuilder();

            // Write the basic HTML header
            finalHtml.AppendLine("<!DOCTYPE html>");
            finalHtml.AppendLine("<html>");
            finalHtml.AppendLine("<head>");
            finalHtml.AppendLine("<meta charset=\"UTF-8\"/>");
            finalHtml.AppendLine($"<title>{WebUtility.HtmlEncode(Path.GetFileNameWithoutExtension(inputPath))}</title>");
            finalHtml.AppendLine("</head>");
            finalHtml.AppendLine("<body>");

            // Loop through each worksheet
            for (int i = 0; i < workbook.Worksheets.Count; i++)
            {
                Worksheet sheet = workbook.Worksheets[i];
                // Set the current worksheet as active
                workbook.Worksheets.ActiveSheetIndex = i;

                // Configure HTML save options to export only the active worksheet
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
                {
                    ExportActiveWorksheetOnly = true,
                    // ExportHeadings refers to column/row headings; not needed for titles
                    ExportHeadings = false,
                    // Keep the generated HTML tidy
                    ExportImagesAsBase64 = true
                };

                // Save the active worksheet to a memory stream
                using (MemoryStream ms = new MemoryStream())
                {
                    workbook.Save(ms, htmlOptions);
                    ms.Position = 0;
                    string sheetHtml = Encoding.UTF8.GetString(ms.ToArray());

                    // Extract the inner body content to avoid nested <html>/<body> tags
                    string bodyContent = ExtractBodyContent(sheetHtml);

                    // Append a top‑level heading with the worksheet name
                    finalHtml.AppendLine($"<h1>{WebUtility.HtmlEncode(sheet.Name)}</h1>");
                    finalHtml.AppendLine(bodyContent);
                }
            }

            // Close the HTML document
            finalHtml.AppendLine("</body>");
            finalHtml.AppendLine("</html>");

            // Write the combined HTML to the output file
            File.WriteAllText(outputPath, finalHtml.ToString(), Encoding.UTF8);
            Console.WriteLine($"Successfully exported workbook to \"{outputPath}\" with worksheet titles as headings.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    private static string ExtractBodyContent(string html)
    {
        const string bodyStartTag = "<body>";
        const string bodyEndTag = "</body>";

        int startIdx = html.IndexOf(bodyStartTag, StringComparison.OrdinalIgnoreCase);
        int endIdx = html.IndexOf(bodyEndTag, StringComparison.OrdinalIgnoreCase);

        if (startIdx >= 0 && endIdx > startIdx)
        {
            startIdx += bodyStartTag.Length;
            return html.Substring(startIdx, endIdx - startIdx).Trim();
        }

        // Fallback: return the whole HTML if body tags are missing
        return html;
    }
}
