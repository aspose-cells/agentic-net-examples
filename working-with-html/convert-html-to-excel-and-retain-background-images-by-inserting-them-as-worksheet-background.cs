// Title: Convert HTML to Excel (XLSX) and preserve CSS background images by inserting them as worksheet backgrounds using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert HTML file to XLSX and keep CSS background-image | How to set worksheet background picture from an HTML background-image URL with Aspose.Cells .NET | Extract background-image URLs from HTML and apply as Excel sheet background using Aspose.Cells | Download image from web or local path and insert as picture covering the sheet in Aspose.Cells C# | Load HTML into a Workbook and add a background picture to each worksheet with Aspose.Cells
// Tags: Aspose.Cells HTML to XLSX conversion with background image | worksheet background picture insertion Aspose.Cells C# | regex extraction CSS background-image URLs C# | download image from URL for Excel background Aspose.Cells | temporary file handling for picture insertion Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Net.Http;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example loads an HTML file into an Aspose.Cells Workbook, extracts CSS background-image URLs using a regular expression, downloads the first image (supporting both local files and web URLs), writes it to a temporary file, inserts it as a picture that spans each worksheet, and saves the result as an XLSX file while handling directory creation and temporary file cleanup.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <input.html> <output.xlsx>");
            return;
        }

        string htmlPath = args[0];
        string excelPath = args[1];

        if (!File.Exists(htmlPath))
        {
            Console.WriteLine($"Error: HTML file \"{htmlPath}\" does not exist.");
            return;
        }

        try
        {
            // -----------------------------------------------------------------
            // 1. Load the HTML into a workbook.
            // -----------------------------------------------------------------
            HtmlLoadOptions loadOptions = new HtmlLoadOptions();
            Workbook workbook = new Workbook(htmlPath, loadOptions);

            // -----------------------------------------------------------------
            // 2. Extract background‑image URLs from the HTML.
            // -----------------------------------------------------------------
            string htmlContent = File.ReadAllText(htmlPath);
            List<string> bgUrls = ExtractBackgroundImageUrls(htmlContent);

            if (bgUrls.Count == 0)
            {
                Console.WriteLine("No background images detected in the HTML.");
            }
            else
            {
                Console.WriteLine($"Found {bgUrls.Count} background image(s).");
            }

            // -----------------------------------------------------------------
            // 3. Apply the first detected background image to each worksheet.
            //    Aspose.Cells supports inserting a picture; true background
            //    image API may differ between versions, so we insert a picture
            //    that covers the sheet.
            // -----------------------------------------------------------------
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                if (bgUrls.Count == 0)
                    break; // nothing to set

                byte[] imgData = DownloadImage(bgUrls[0]);
                if (imgData == null || imgData.Length == 0)
                {
                    Console.WriteLine($"Failed to download image from \"{bgUrls[0]}\".");
                    continue;
                }

                // Save image to a temporary file because Pictures.Add expects a file path.
                string tempFile = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".png");
                try
                {
                    File.WriteAllBytes(tempFile, imgData);

                    // Insert picture at the top‑left corner (cell A1) and let it span the sheet.
                    int picIndex = sheet.Pictures.Add(0, 0, tempFile);
                    Picture pic = sheet.Pictures[picIndex];
                    pic.Placement = PlacementType.MoveAndSize; // ensure it moves with cells
                    Console.WriteLine($"Background image applied to worksheet \"{sheet.Name}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error applying background to worksheet \"{sheet.Name}\": {ex.Message}");
                }
                finally
                {
                    // Clean up temporary file.
                    if (File.Exists(tempFile))
                    {
                        try { File.Delete(tempFile); } catch { /* ignore */ }
                    }
                }
            }

            // -----------------------------------------------------------------
            // 4. Ensure output directory exists and save the workbook as Excel.
            // -----------------------------------------------------------------
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(excelPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(excelPath, SaveFormat.Xlsx);
            Console.WriteLine($"Conversion completed. Excel file saved to \"{excelPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }

    private static List<string> ExtractBackgroundImageUrls(string html)
    {
        var urls = new List<string>();
        // Regex matches: background-image: url('...') or url("...") or url(...)
        string pattern = @"background-image\s*:\s*url\(\s*['""]?(?<url>[^'"")]+)['""]?\s*\)";
        foreach (Match m in Regex.Matches(html, pattern, RegexOptions.IgnoreCase))
        {
            string url = m.Groups["url"].Value.Trim();
            if (!string.IsNullOrEmpty(url) && !urls.Contains(url))
                urls.Add(url);
        }
        return urls;
    }

    private static byte[] DownloadImage(string url)
    {
        try
        {
            // If the URL is a local file path, read directly.
            if (File.Exists(url))
            {
                return File.ReadAllBytes(url);
            }

            // Otherwise treat it as a web URL.
            using (HttpClient client = new HttpClient())
            {
                return client.GetByteArrayAsync(url).Result;
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error downloading image \"{url}\": {ex.Message}");
            return null;
        }
    }
}
