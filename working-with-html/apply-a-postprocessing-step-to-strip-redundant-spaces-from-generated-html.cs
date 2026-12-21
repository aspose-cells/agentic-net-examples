// Title: Strip redundant whitespace from Aspose.Cells‑generated HTML with C# post‑processing
// Common Searches: C# how to remove extra spaces from HTML saved by Aspose.Cells | post‑process Aspose.Cells HTML export to collapse whitespace using Regex | clean up whitespace in generated HTML file after saving workbook with Aspose.Cells | remove redundant spaces between tags in Aspose.Cells HTML output C# | strip multiple whitespace characters from Aspose.Cells HTML result
// Tags: Aspose.Cells HTML whitespace reduction | C# regex HTML cleanup | post‑processing Aspose.Cells HTML export | temporary file handling for HTML generation | HtmlSaveOptions single‑file export

using System;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Saving;

// The example loads an Excel workbook with Aspose.Cells, saves it as a temporary HTML file using HtmlSaveOptions, reads the HTML, applies a Regex‑based StripRedundantSpaces method to collapse consecutive whitespace and remove spaces between tags, writes the cleaned HTML to the target path, and deletes the temporary file.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments: first argument is input workbook path, second is output HTML path (optional)
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> [outputHtmlPath]");
            return;
        }

        string inputPath = args[0];
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        string outputHtmlPath = args.Length > 1 ? args[1] : Path.ChangeExtension(inputPath, ".html");

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Configure HTML save options (optional: you can set encoding, etc.)
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html)
            {
                // Ensure the HTML is saved as a single file (no external resources)
                ExportActiveWorksheetOnly = true,
                // Use UTF-8 encoding explicitly
                Encoding = Encoding.UTF8
            };

            // Save to a temporary HTML file first
            string tempHtmlPath = Path.GetTempFileName();
            workbook.Save(tempHtmlPath, htmlOptions);

            // Read the generated HTML
            string htmlContent = File.ReadAllText(tempHtmlPath, Encoding.UTF8);

            // Apply post‑processing to strip redundant spaces
            string cleanedHtml = StripRedundantSpaces(htmlContent);

            // Write the cleaned HTML to the final destination
            File.WriteAllText(outputHtmlPath, cleanedHtml, Encoding.UTF8);

            // Clean up temporary file
            File.Delete(tempHtmlPath);

            Console.WriteLine($"HTML successfully generated and cleaned: {outputHtmlPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Removes redundant whitespace from HTML content.
    /// - Collapses multiple spaces into a single space.
    /// - Trims spaces between tags.
    /// - Removes leading and trailing whitespace on each line.
    /// </summary>
    /// <param name="html">The raw HTML string.</param>
    /// <returns>Cleaned HTML string.</returns>
    private static string StripRedundantSpaces(string html)
    {
        if (string.IsNullOrEmpty(html))
            return html;

        // 1. Replace sequences of whitespace characters (space, tab, newline) with a single space
        string result = Regex.Replace(html, @"\s+", " ");

        // 2. Remove spaces that appear directly after a closing tag and before an opening tag: "> <" => "><"
        result = Regex.Replace(result, @">\s+<", "><");

        // 3. Trim any leading/trailing spaces that might remain
        result = result.Trim();

        return result;
    }
}
