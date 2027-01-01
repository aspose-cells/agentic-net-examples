using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Step 1: Create a simple workbook with some data
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        cells["A1"].PutValue("Product");
        cells["B1"].PutValue("Price");
        cells["A2"].PutValue("Apple");
        cells["B2"].PutValue(1.99);
        cells["A3"].PutValue("Banana");
        cells["B3"].PutValue(0.99);

        // Step 2: Save the workbook as HTML using default HtmlSaveOptions
        string htmlPath = "output.html";
        HtmlSaveOptions htmlOptions = new HtmlSaveOptions(); // default options (ExportComments is true by default)

        try
        {
            workbook.Save(htmlPath, htmlOptions);
            Console.WriteLine($"Workbook saved to HTML at '{Path.GetFullPath(htmlPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error during HTML export: " + ex.Message);
            return;
        }

        // Step 3: Load the generated HTML file safely
        string htmlContent;
        try
        {
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine($"HTML file not found at '{Path.GetFullPath(htmlPath)}'.");
                return;
            }

            htmlContent = File.ReadAllText(htmlPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to read the HTML file: " + ex.Message);
            return;
        }

        // Step 4: Verify that only standard comment tags are present
        // Detect any downlevel revealed comment pattern: <![if ...]> ... <![endif]>
        bool containsDownlevelRevealed = Regex.IsMatch(
            htmlContent,
            @"<!\[[^\]]+\]>",
            RegexOptions.IgnoreCase);

        if (containsDownlevelRevealed)
        {
            Console.WriteLine("FAILURE: Downlevel revealed comment(s) detected in the HTML output.");
        }
        else
        {
            // Optionally, confirm that standard comments exist (if expected)
            bool hasStandardComments = Regex.IsMatch(
                htmlContent,
                @"<!--.*?-->",
                RegexOptions.Singleline);

            Console.WriteLine("SUCCESS: HTML contains only standard comment tags.");
            Console.WriteLine($"Standard comments present: {hasStandardComments}");
        }

        // Optional: Output a snippet of the HTML for manual inspection
        Console.WriteLine("\n--- HTML snippet (first 500 characters) ---");
        Console.WriteLine(htmlContent.Length > 500
            ? htmlContent.Substring(0, 500) + "..."
            : htmlContent);
    }
}