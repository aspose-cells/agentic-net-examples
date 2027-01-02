using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsImageMapDemo
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage:
        ///   AsposeCellsImageMapDemo.exe <workbookPath> <outputFolder> [urlListFile]
        ///   - workbookPath : path to the source Excel file.
        ///   - outputFolder : folder where TIFF images and HTML will be written.
        ///   - urlListFile  : optional text file (one URL per line) that maps each page to a link.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: AsposeCellsImageMapDemo.exe <workbookPath> <outputFolder> [urlListFile]");
                return;
            }

            string workbookPath = args[0];
            string outputFolder = args[1];
            string? urlListPath = args.Length >= 3 ? args[2] : null;

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Workbook not found: {workbookPath}");
                return;
            }

            try
            {
                // Ensure output folder exists
                Directory.CreateDirectory(outputFolder);

                // Load workbook
                Workbook workbook = new Workbook(workbookPath);

                // Load URLs (optional)
                List<string> pageUrls = LoadUrls(urlListPath);
                int globalPageIndex = 0; // used to pick URL for each rendered page

                // Build HTML header
                List<string> htmlLines = new List<string>
                {
                    "<!DOCTYPE html>",
                    "<html lang=\"en\">",
                    "<head>",
                    "    <meta charset=\"UTF-8\">",
                    "    <title>Workbook Image Map</title>",
                    "</head>",
                    "<body>"
                };

                // Rendering options (common for all pages)
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Tiff,
                    HorizontalResolution = 96, // DPI – used for coordinate conversion
                    VerticalResolution = 96,
                    OnePagePerSheet = false // we will render per page manually
                };

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                    try
                    {
                        int pageCount = sheetRender.PageCount;

                        for (int page = 0; page < pageCount; page++)
                        {
                            // Build safe file name
                            string safeSheetName = MakeFileSystemSafe(sheet.Name);
                            string tiffFileName = $"{safeSheetName}_page{page + 1}.tiff";
                            string tiffFullPath = Path.Combine(outputFolder, tiffFileName);

                            // Render the page to TIFF
                            sheetRender.ToImage(page, tiffFullPath);

                            // Get page size in inches (returns float[2] => width, height)
                            float[] sizeInch = sheetRender.GetPageSizeInch(page);
                            float widthInch = sizeInch[0];
                            float heightInch = sizeInch[1];

                            int widthPx = (int)Math.Round(widthInch * renderOptions.HorizontalResolution);
                            int heightPx = (int)Math.Round(heightInch * renderOptions.VerticalResolution);

                            // Determine URL for this page
                            string pageUrl = globalPageIndex < pageUrls.Count ? pageUrls[globalPageIndex] : "#";

                            // Build HTML for this image + map
                            string mapName = $"map_{safeSheetName}_p{page + 1}";
                            htmlLines.Add($"    <h3>{sheet.Name} – Page {page + 1}</h3>");
                            htmlLines.Add($"    <img src=\"{tiffFileName}\" usemap=\"#{mapName}\" alt=\"{sheet.Name} page {page + 1}\" width=\"{widthPx}\" height=\"{heightPx}\" />");
                            htmlLines.Add($"    <map name=\"{mapName}\">");
                            htmlLines.Add($"        <area shape=\"rect\" coords=\"0,0,{widthPx},{heightPx}\" href=\"{pageUrl}\" alt=\"Link for page {page + 1}\" />");
                            htmlLines.Add("    </map>");
                            htmlLines.Add("<br/>");

                            globalPageIndex++;
                        }
                    }
                    finally
                    {
                        // Release resources used by SheetRender
                        sheetRender.Dispose();
                    }
                }

                // Close HTML
                htmlLines.Add("</body>");
                htmlLines.Add("</html>");

                // Write HTML file
                string htmlPath = Path.Combine(outputFolder, "WorkbookImageMap.html");
                File.WriteAllLines(htmlPath, htmlLines);
                Console.WriteLine($"HTML image map generated at: {htmlPath}");
                Console.WriteLine("TIFF pages generated in the same folder.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Loads URLs from a text file (one per line). If the file is missing or empty,
        /// returns an empty list – callers will substitute a placeholder (“#”).
        /// </summary>
        private static List<string> LoadUrls(string? urlListPath)
        {
            List<string> urls = new List<string>();
            if (!string.IsNullOrEmpty(urlListPath) && File.Exists(urlListPath))
            {
                foreach (string line in File.ReadAllLines(urlListPath))
                {
                    string trimmed = line.Trim();
                    if (!string.IsNullOrEmpty(trimmed))
                        urls.Add(trimmed);
                }
            }
            return urls;
        }

        /// <summary>
        /// Makes a string safe for use as a file name by removing or replacing invalid characters.
        /// </summary>
        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}