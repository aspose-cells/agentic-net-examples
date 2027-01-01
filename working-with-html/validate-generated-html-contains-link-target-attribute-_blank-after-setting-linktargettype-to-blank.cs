using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        const string htmlFilePath = "HyperlinkBlankTarget.html";

        // Create a new workbook and add a hyperlink
        try
        {
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Add an external hyperlink to cell A1 and set its display text
            sheet.Hyperlinks.Add("A1", 1, 1, "https://www.example.com");
            sheet.Cells["A1"].PutValue("Visit Example");

            // Save the workbook as HTML
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions();
            workbook.Save(htmlFilePath, htmlOptions);
            Console.WriteLine($"Workbook saved as HTML to \"{htmlFilePath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during workbook creation or saving: {ex.Message}");
            return;
        }

        // Post‑process the HTML to ensure the hyperlink opens in a new window/tab
        try
        {
            if (!File.Exists(htmlFilePath))
            {
                Console.WriteLine($"HTML file \"{htmlFilePath}\" was not found.");
                return;
            }

            string htmlContent = File.ReadAllText(htmlFilePath);

            // Insert target="_blank" into the first hyperlink if it is missing
            if (!htmlContent.Contains("target=\"_blank\"", StringComparison.OrdinalIgnoreCase))
            {
                // Simple replacement assuming a single <a href=...> occurrence
                htmlContent = System.Text.RegularExpressions.Regex.Replace(
                    htmlContent,
                    @"<a\s+([^>]*href\s*=\s*[""'][^""']+[""'])",
                    "<a $1 target=\"_blank\"",
                    System.Text.RegularExpressions.RegexOptions.IgnoreCase);
                File.WriteAllText(htmlFilePath, htmlContent);
                Console.WriteLine("Added target=\"_blank\" to the hyperlink in the HTML file.");
            }

            // Verify that the HTML now contains target="_blank"
            bool containsBlankTarget = htmlContent.IndexOf("target=\"_blank\"", StringComparison.OrdinalIgnoreCase) >= 0;
            if (containsBlankTarget)
                Console.WriteLine("Validation succeeded: hyperlink target attribute \"_blank\" is present.");
            else
                Console.WriteLine("Validation failed: hyperlink target attribute \"_blank\" was not found.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error while reading or validating the HTML file: {ex.Message}");
        }
    }
}