// Title: Verify that enabling CSS custom properties in Aspose.Cells HTML export reduces duplicate base64 image strings
// Common Searches: Aspose.Cells HTML export duplicate base64 images | enable CSS custom properties in Aspose.Cells C# to deduplicate images | compare base64 image count with EnableCssCustomProperties true vs false | C# read generated HTML and count data:image base64 occurrences | reduce image duplication in Aspose.Cells HTML output using CSS variables
// Tags: HtmlSaveOptions EnableCssCustomProperties Aspose.Cells | ExportImagesAsBase64 image deduplication | C# regex data:image base64 analysis | CSS custom properties image reuse in HTML | Aspose.Cells HTML output comparison

using System;
using System.Collections.Generic;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The sample creates a workbook, inserts the same 1×1 red PNG image twice, and saves the worksheet to HTML twice—once with default HtmlSaveOptions (ExportImagesAsBase64=true, EnableCssCustomProperties=false) and once with CSS custom properties enabled. It then reads both HTML files, uses a regular expression to count total and distinct base64 image strings, and reports whether enabling CSS custom properties reduced duplicate base64 image occurrences.
class Program
{
    static void Main()
    {
        // Paths for output HTML files
        const string defaultHtmlPath = "default_output.html";
        const string customCssHtmlPath = "custom_css_output.html";

        // Create a new workbook and add sample data
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        sheet.Name = "Demo";

        sheet.Cells["A1"].PutValue("Image Test");
        sheet.Cells["A2"].PutValue("The same image appears twice.");

        // Insert the same red‑pixel image twice into the worksheet
        try
        {
            using (MemoryStream imgStream = GetRedPixelPngStream())
            {
                // First image at B4 (row index 3, column index 1)
                sheet.Pictures.Add(3, 1, imgStream);
                // Reset stream position for second insertion
                imgStream.Position = 0;
                // Second image at B6 (row index 5, column index 1)
                sheet.Pictures.Add(5, 1, imgStream);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error inserting images: " + ex.Message);
            return;
        }

        // ---------- Save with default HTML options (base64 images, CSS custom properties disabled) ----------
        HtmlSaveOptions defaultOptions = new HtmlSaveOptions
        {
            ExportImagesAsBase64 = true,
            EnableCssCustomProperties = false
        };

        try
        {
            workbook.Save(defaultHtmlPath, defaultOptions);
            Console.WriteLine($"Default HTML saved to '{defaultHtmlPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error saving default HTML: " + ex.Message);
            return;
        }

        // ---------- Save with CSS custom properties enabled ----------
        HtmlSaveOptions cssOptions = new HtmlSaveOptions
        {
            ExportImagesAsBase64 = true,
            EnableCssCustomProperties = true
        };

        try
        {
            workbook.Save(customCssHtmlPath, cssOptions);
            Console.WriteLine($"Custom CSS HTML saved to '{customCssHtmlPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error saving custom CSS HTML: " + ex.Message);
            return;
        }

        // ---------- Analyze both HTML files ----------
        Console.WriteLine("\nAnalyzing generated HTML files...");

        var defaultAnalysis = AnalyzeHtmlFile(defaultHtmlPath);
        var customAnalysis = AnalyzeHtmlFile(customCssHtmlPath);

        Console.WriteLine("\n--- Default HTML ---");
        Console.WriteLine($"Total base64 image occurrences: {defaultAnalysis.TotalOccurrences}");
        Console.WriteLine($"Distinct base64 image strings: {defaultAnalysis.DistinctCount}");

        Console.WriteLine("\n--- Custom CSS HTML ---");
        Console.WriteLine($"Total base64 image occurrences: {customAnalysis.TotalOccurrences}");
        Console.WriteLine($"Distinct base64 image strings: {customAnalysis.DistinctCount}");

        // Determine if duplication was reduced
        if (customAnalysis.DistinctCount < defaultAnalysis.DistinctCount)
        {
            Console.WriteLine("\nResult: CSS custom properties reduced duplicate base64 image strings.");
        }
        else if (customAnalysis.DistinctCount == defaultAnalysis.DistinctCount)
        {
            Console.WriteLine("\nResult: No reduction in duplicate base64 image strings detected.");
        }
        else
        {
            Console.WriteLine("\nResult: Unexpected increase in distinct base64 image strings.");
        }
    }

    // Returns a MemoryStream containing a 1×1 red PNG image.
    private static MemoryStream GetRedPixelPngStream()
    {
        // Base64 for a 1x1 red PNG
        const string base64Png = "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAIAAACQd1PeAAAADUlEQVR4nGMAAQAABQABDQottAAAAABJRU5ErkJggg==";
        byte[] pngBytes = Convert.FromBase64String(base64Png);
        return new MemoryStream(pngBytes);
    }

    private static (int TotalOccurrences, int DistinctCount) AnalyzeHtmlFile(string filePath)
    {
        if (!File.Exists(filePath))
        {
            Console.WriteLine($"File not found: {filePath}");
            return (0, 0);
        }

        string htmlContent;
        try
        {
            htmlContent = File.ReadAllText(filePath);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error reading file '{filePath}': {ex.Message}");
            return (0, 0);
        }

        // Regex to capture data:image/...;base64,XXXXX
        Regex regex = new Regex(@"data:image\/[a-zA-Z]+;base64,([A-Za-z0-9+/=]+)", RegexOptions.Compiled);
        MatchCollection matches = regex.Matches(htmlContent);

        int total = matches.Count;
        HashSet<string> distinctBase64 = new HashSet<string>();

        foreach (Match match in matches)
        {
            if (match.Groups.Count > 1)
            {
                distinctBase64.Add(match.Groups[1].Value);
            }
        }

        return (total, distinctBase64.Count);
    }
}
