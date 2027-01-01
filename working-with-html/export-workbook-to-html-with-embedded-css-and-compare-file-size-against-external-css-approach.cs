// Title: Save an Aspose.Cells workbook as HTML with embedded CSS versus external CSS and compare file sizes in C#
// Common Searches: C# Aspose.Cells export workbook to HTML with CSS embedded in the same file | How to generate a separate CSS file when saving Excel to HTML using Aspose.Cells | Compare size of HTML output with embedded CSS vs external CSS using Aspose.Cells HtmlSaveOptions | Aspose.Cells HtmlSaveOptions ExportWorksheetCSSSeparately true example in .NET | Embed chart images as base64 in HTML export with Aspose.Cells C#
// Tags: Aspose.Cells HtmlSaveOptions embedded CSS export | Aspose.Cells external CSS generation | HTML size comparison embedded vs external CSS Aspose.Cells | Base64 image embedding Aspose.Cells HTML output | C# workbook to HTML conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The sample creates a workbook with data and a column chart, then saves two HTML files using Aspose.Cells: one with CSS embedded directly in the HTML and another with CSS written to a separate .css file, both embedding chart images as base64. It measures the file sizes of the embedded HTML, the external HTML, and the external CSS, calculates the total size for the external approach, and prints which method results in a smaller overall file size.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a sample workbook (or load an existing one)
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Sample";

            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(1.20);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(0.80);
            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(2.50);

            // Add a simple chart to ensure some CSS is generated
            int chartIdx = ws.Charts.Add(ChartType.Column, 6, 0, 20, 10);
            Chart chart = ws.Charts[chartIdx];
            chart.NSeries.Add("B2:B4", false);
            chart.NSeries.CategoryData = "A2:A4";

            // ------------------------------------------------------------
            // 2. Prepare output folder
            // ------------------------------------------------------------
            string outDir = Path.Combine(Directory.GetCurrentDirectory(), "output");
            Directory.CreateDirectory(outDir);

            // ------------------------------------------------------------
            // 3. Export with embedded CSS (no external .css file)
            // ------------------------------------------------------------
            HtmlSaveOptions optEmbedded = new HtmlSaveOptions
            {
                ExportWorksheetCSSSeparately = false, // embed CSS into the HTML
                ExportImagesAsBase64 = true           // embed images as base64 strings
            };
            string embeddedHtmlPath = Path.Combine(outDir, "EmbeddedCss.html");
            workbook.Save(embeddedHtmlPath, optEmbedded);

            // ------------------------------------------------------------
            // 4. Export with external CSS (separate .css file)
            // ------------------------------------------------------------
            HtmlSaveOptions optExternal = new HtmlSaveOptions
            {
                ExportWorksheetCSSSeparately = true, // generate a separate CSS file
                ExportImagesAsBase64 = true
            };
            string externalHtmlPath = Path.Combine(outDir, "ExternalCss.html");
            workbook.Save(externalHtmlPath, optExternal);

            // The external CSS file will have the same name as the HTML file but with .css extension
            string externalCssPath = Path.ChangeExtension(externalHtmlPath, ".css");

            // ------------------------------------------------------------
            // 5. Compare file sizes
            // ------------------------------------------------------------
            long embeddedSize = new FileInfo(embeddedHtmlPath).Length;
            long externalHtmlSize = new FileInfo(externalHtmlPath).Length;
            long externalCssSize = File.Exists(externalCssPath) ? new FileInfo(externalCssPath).Length : 0;
            long totalExternalSize = externalHtmlSize + externalCssSize;

            Console.WriteLine("=== Export Size Comparison ===");
            Console.WriteLine($"Embedded CSS HTML size          : {embeddedSize} bytes");
            Console.WriteLine($"External CSS HTML size          : {externalHtmlSize} bytes");
            Console.WriteLine($"External CSS file size          : {externalCssSize} bytes");
            Console.WriteLine($"Total (HTML + CSS) size         : {totalExternalSize} bytes");
            Console.WriteLine();

            if (embeddedSize < totalExternalSize)
                Console.WriteLine("Result: Embedded CSS approach yields a smaller overall file.");
            else if (embeddedSize > totalExternalSize)
                Console.WriteLine("Result: External CSS approach yields a smaller overall file.");
            else
                Console.WriteLine("Result: Both approaches produce the same total size.");

            Console.WriteLine("\nFiles are saved in: " + outDir);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
