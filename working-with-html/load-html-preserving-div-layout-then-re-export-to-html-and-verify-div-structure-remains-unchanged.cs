// Title: Preserve DIV Layout When Loading and Saving HTML with Aspose.Cells in C#
// Common Searches: C# load HTML into Aspose.Cells workbook without losing DIV hierarchy | how to ensure DIV tags stay the same after saving workbook to HTML with Aspose.Cells | Aspose.Cells HtmlSaveOptions option to keep original DIV layout in exported HTML | compare original and regenerated HTML DIV structures using C# | extract and normalize DIV opening tags for HTML validation in C#
// Tags: html to workbook conversion preserving div Aspose.Cells | htmlsaveoptions preserve div layout c# | div element comparison after workbook export | regex extraction of div tags c# | attribute sorting for html tag normalization c#

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example demonstrates loading an HTML file into an Aspose.Cells Workbook while preserving the original <div> layout, saving the workbook back to HTML using HtmlSaveOptions, and then programmatically verifying that the DIV structure has not changed. It uses LoadOptions for HTML, optionally the ExportToHtmlPreserveDiv flag, reads both files, extracts DIV elements with a regular expression, normalizes opening tags by collapsing whitespace and sorting attributes, and compares the count and normalized tags to confirm structural integrity.
class Program
{
    static void Main()
    {
        // Paths – adjust as needed
        string inputHtmlPath = "input.html";
        string outputHtmlPath = "output_preserved.html";

        // Verify input file exists
        if (!File.Exists(inputHtmlPath))
        {
            Console.WriteLine($"Error: Input HTML file not found at '{inputHtmlPath}'.");
            return;
        }

        try
        {
            // ------------------------------------------------------------
            // 1. Load the HTML file into a Workbook while preserving layout
            // ------------------------------------------------------------
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
            Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

            // ------------------------------------------------------------
            // 2. Save the workbook back to HTML (DIV layout is preserved by default in recent versions)
            // ------------------------------------------------------------
            HtmlSaveOptions saveOptions = new HtmlSaveOptions();
            // If a newer version supports ExportToHtmlPreserveDiv, uncomment the line below:
            // saveOptions.ExportToHtmlPreserveDiv = true;

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputHtmlPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                Directory.CreateDirectory(outputDir);

            workbook.Save(outputHtmlPath, saveOptions);
            Console.WriteLine($"Workbook saved to HTML at '{outputHtmlPath}'.");

            // ------------------------------------------------------------
            // 3. Verify that the DIV structure of the original and saved HTML matches
            // ------------------------------------------------------------
            string originalHtml = File.ReadAllText(inputHtmlPath);
            string regeneratedHtml = File.ReadAllText(outputHtmlPath);

            var originalDivs = ExtractDivElements(originalHtml);
            var regeneratedDivs = ExtractDivElements(regeneratedHtml);

            bool structureMatches = originalDivs.Count == regeneratedDivs.Count;

            if (structureMatches)
            {
                for (int i = 0; i < originalDivs.Count; i++)
                {
                    string origTag = NormalizeTag(originalDivs[i].OpeningTag);
                    string regenTag = NormalizeTag(regeneratedDivs[i].OpeningTag);
                    if (!origTag.Equals(regenTag, StringComparison.OrdinalIgnoreCase))
                    {
                        structureMatches = false;
                        Console.WriteLine($"Mismatch found in DIV #{i + 1} opening tag.");
                        Console.WriteLine($"Original:   {origTag}");
                        Console.WriteLine($"Regenerated:{regenTag}");
                        break;
                    }
                }
            }

            if (structureMatches)
                Console.WriteLine("Verification succeeded: DIV structure is unchanged after re‑export.");
            else
            {
                Console.WriteLine("Verification failed: DIV structure differs after re‑export.");
                Console.WriteLine($"Original DIV count:   {originalDivs.Count}");
                Console.WriteLine($"Regenerated DIV count:{regeneratedDivs.Count}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }

    // Helper class to hold a DIV's opening tag and its full content
    private class DivElement
    {
        public string OpeningTag { get; set; } = string.Empty;
        public string FullContent { get; set; } = string.Empty;
    }

    // Extracts all DIV elements (including nested ones) from an HTML string.
    private static List<DivElement> ExtractDivElements(string html)
    {
        var divList = new List<DivElement>();
        // Simple regex for well‑formed HTML where DIVs are not overlapping.
        string pattern = @"<div\b[^>]*>(.*?)</div>";
        foreach (Match match in Regex.Matches(html, pattern, RegexOptions.Singleline | RegexOptions.IgnoreCase))
        {
            string fullDiv = match.Value;
            string openingTag = Regex.Match(fullDiv, @"^<div\b[^>]*>", RegexOptions.IgnoreCase).Value;
            divList.Add(new DivElement { OpeningTag = openingTag, FullContent = fullDiv });
        }
        return divList;
    }

    // Normalizes a tag by removing excess whitespace and ordering attributes alphabetically.
    private static string NormalizeTag(string tag)
    {
        // Collapse whitespace
        string cleaned = Regex.Replace(tag, @"\s+", " ").Trim();

        // Extract tag name
        var nameMatch = Regex.Match(cleaned, @"^<(\w+)");
        if (!nameMatch.Success) return cleaned;

        string tagName = nameMatch.Groups[1].Value;
        var attrMatches = Regex.Matches(cleaned, @"(\w+)=[""']([^""']*)[""']");

        var attrs = new List<string>();
        foreach (Match m in attrMatches)
            attrs.Add($"{m.Groups[1].Value}=\"{m.Groups[2].Value}\"");

        attrs.Sort(StringComparer.OrdinalIgnoreCase);
        return $"<{tagName} {string.Join(" ", attrs)}>";
    }
}
