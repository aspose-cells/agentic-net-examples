// Title: Export Excel chart images as PNG files when saving a workbook to HTML with Aspose.Cells for .NET and verify the image references
// Common Searches: Aspose.Cells C# save workbook to HTML with chart images as PNG files | how to configure HtmlSaveOptions to export chart images as separate PNG files in Aspose.Cells | C# code to check that chart image sources in generated HTML end with .png using Aspose.Cells | verify chart image file types in HTML output produced by Aspose.Cells .NET | export Excel chart images as PNG instead of base64 with Aspose.Cells HtmlSaveOptions
// Tags: Aspose.Cells HtmlSaveOptions export chart PNG | C# export Excel chart images as separate files | validate chart image extensions in HTML output | Aspose.Cells generate HTML with external image files | regex extract img src for chart verification C#

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads or creates an Excel workbook containing a column chart, sets HtmlSaveOptions to generate external PNG files for chart images, saves the workbook as HTML, then reads the HTML, extracts <img> tags with a regex, counts chart images, confirms each source ends with ".png", and reports success or warnings.
class Program
{
    static void Main()
    {
        // Paths for workbook and HTML output
        string workbookPath = "ChartDemo.xlsx";
        string htmlPath = "ChartDemo.html";

        Workbook wb = null;

        try
        {
            // -------------------------------------------------------------
            // 1. Load existing workbook or create a new one with a chart
            // -------------------------------------------------------------
            if (File.Exists(workbookPath))
            {
                wb = new Workbook(workbookPath);
            }
            else
            {
                wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                Cells cells = ws.Cells;

                // Sample data
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");
                cells["A2"].PutValue("Jan");
                cells["A3"].PutValue("Feb");
                cells["A4"].PutValue("Mar");
                cells["B2"].PutValue(10);
                cells["B3"].PutValue(20);
                cells["B4"].PutValue(30);

                // Add a column chart
                int chartIndex = ws.Charts.Add(ChartType.Column, 5, 0, 20, 8);
                Chart chart = ws.Charts[chartIndex];
                chart.NSeries.Add("B2:B4", true);
                chart.NSeries.CategoryData = "A2:A4";

                // Save for future runs
                wb.Save(workbookPath);
            }

            // -------------------------------------------------------------
            // 2. Configure HTML save options – export chart images as PNG
            // -------------------------------------------------------------
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions(SaveFormat.Html);
            // By default Aspose.Cells exports chart images as PNG, so no explicit property is required.
            htmlOptions.ExportImagesAsBase64 = false; // Separate image files

            // Ensure folder for generated images exists
            string imageFolder = Path.Combine(Path.GetDirectoryName(htmlPath) ?? string.Empty, "ChartDemo_files");
            if (!Directory.Exists(imageFolder))
                Directory.CreateDirectory(imageFolder);

            // Save workbook as HTML
            wb.Save(htmlPath, htmlOptions);
            Console.WriteLine($"Workbook saved as HTML to '{htmlPath}' with chart images in PNG format.");

            // -------------------------------------------------------------
            // 3. Verify that chart images referenced in the HTML are PNG files
            // -------------------------------------------------------------
            if (!File.Exists(htmlPath))
            {
                Console.WriteLine("Error: HTML file was not created.");
                return;
            }

            string htmlContent = File.ReadAllText(htmlPath);
            Regex imgSrcRegex = new Regex(@"<img[^>]+src\s*=\s*[""']([^""']+)[""']", RegexOptions.IgnoreCase);
            MatchCollection matches = imgSrcRegex.Matches(htmlContent);

            int chartImgCount = 0;
            int pngCount = 0;

            foreach (Match match in matches)
            {
                string src = match.Groups[1].Value;
                if (src.IndexOf("chart", StringComparison.OrdinalIgnoreCase) >= 0)
                {
                    chartImgCount++;
                    if (src.EndsWith(".png", StringComparison.OrdinalIgnoreCase))
                        pngCount++;
                    else
                        Console.WriteLine($"Warning: Chart image '{src}' is not a PNG file.");
                }
            }

            if (chartImgCount == 0)
                Console.WriteLine("No chart images were found in the generated HTML.");
            else if (pngCount == chartImgCount)
                Console.WriteLine($"Success: All {chartImgCount} chart image(s) are PNG files.");
            else
                Console.WriteLine($"Verification failed: {pngCount} out of {chartImgCount} chart image(s) are PNG.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
        finally
        {
            // Clean up resources
            wb?.Dispose();
        }
    }
}
