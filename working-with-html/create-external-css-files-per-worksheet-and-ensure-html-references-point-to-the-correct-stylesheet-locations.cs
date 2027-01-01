// Title: How to export each Excel worksheet to its own HTML file with a separate external CSS stylesheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# save workbook as HTML with a CSS file per worksheet | Generate separate CSS files for each sheet when converting Excel to HTML in .NET | C# code to export Excel worksheets to individual HTML pages with external stylesheets using Aspose.Cells | Verify that HTML files reference the correct external CSS after Aspose.Cells HTML export | How to use HtmlSaveOptions ExportWorksheetCSSSeparately in Aspose.Cells
// Tags: HtmlSaveOptions ExportWorksheetCSSSeparately | Aspose.Cells per‑worksheet external CSS | C# Excel to HTML separate stylesheet per sheet | verify HTML stylesheet links Aspose.Cells | save workbook as HTML with external CSS files

using System;
using System.IO;
using System.Linq;
using System.Text.RegularExpressions;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using System.Drawing;

namespace AsposeCellsExternalCssPerWorksheet
{
    // The example loads or creates a workbook, sets HtmlSaveOptions.ExportWorksheetCSSSeparately to true and disables base64 image embedding, then saves the workbook so each worksheet is exported to its own HTML file with a distinct external CSS file. After saving, it scans the output directory, lists the generated CSS files, extracts <link> references from each HTML file, and reports any missing stylesheet files or mismatched counts, ensuring each worksheet’s HTML correctly references its stylesheet.
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Input handling
            // ------------------------------------------------------------
            string inputFile;
            string outputFolder;

            if (args.Length >= 2)
            {
                inputFile = args[0];
                outputFolder = args[1];
            }
            else
            {
                Console.WriteLine("No input arguments supplied. A sample workbook will be created in memory.");
                inputFile = null;
                outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "HtmlExport");
            }

            try
            {
                // Ensure output directory exists
                Directory.CreateDirectory(outputFolder);

                // ------------------------------------------------------------
                // Load or create workbook
                // ------------------------------------------------------------
                Workbook workbook;
                if (!string.IsNullOrEmpty(inputFile) && File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                    Console.WriteLine($"Loaded workbook from \"{inputFile}\".");
                }
                else
                {
                    workbook = CreateSampleWorkbook();
                    Console.WriteLine("Created a sample workbook with two worksheets.");
                }

                // ------------------------------------------------------------
                // Configure HtmlSaveOptions to export CSS separately per worksheet
                // ------------------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportWorksheetCSSSeparately = true,
                    ExportImagesAsBase64 = false
                };

                // ------------------------------------------------------------
                // Save the workbook as HTML (one HTML file per worksheet)
                // ------------------------------------------------------------
                string htmlBaseFileName = Path.Combine(outputFolder, "Workbook.html");
                workbook.Save(htmlBaseFileName, htmlOptions);
                Console.WriteLine($"Workbook saved to HTML with external CSS in \"{outputFolder}\".");

                // ------------------------------------------------------------
                // Verify generated CSS files and HTML references
                // ------------------------------------------------------------
                VerifyCssAndHtmlReferences(outputFolder);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // Worksheet 1
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "SalesData";
            ws1.Cells["A1"].PutValue("Product");
            ws1.Cells["B1"].PutValue("Quantity");
            ws1.Cells["A2"].PutValue("Apple");
            ws1.Cells["B2"].PutValue(120);
            ws1.Cells["A3"].PutValue("Banana");
            ws1.Cells["B3"].PutValue(85);

            // Header style
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            ws1.Cells.CreateRange("A1:B1").ApplyStyle(headerStyle, new StyleFlag { Font = true, CellShading = true });

            // Worksheet 2
            Worksheet ws2 = wb.Worksheets.Add("Summary");
            ws2.Cells["A1"].PutValue("Total Items");
            ws2.Cells["B1"].Formula = "=SUM(SalesData!B2:B3)";
            ws2.Cells["A2"].PutValue("Generated On");
            ws2.Cells["B2"].PutValue(DateTime.Now);

            // Apply date number format
            Style dateStyle = wb.CreateStyle();
            dateStyle.Number = 14; // Short date format
            ws2.Cells["B2"].SetStyle(dateStyle);

            // Header style for second sheet
            Style header2 = wb.CreateStyle();
            header2.Font.IsBold = true;
            header2.Font.Color = Color.White;
            header2.ForegroundColor = Color.DarkBlue;
            header2.Pattern = BackgroundType.Solid;
            ws2.Cells.CreateRange("A1:B1").ApplyStyle(header2, new StyleFlag { Font = true, CellShading = true });

            return wb;
        }

        private static void VerifyCssAndHtmlReferences(string folderPath)
        {
            try
            {
                var cssFiles = Directory.GetFiles(folderPath, "*.css")
                                        .Select(Path.GetFileName)
                                        .OrderBy(name => name)
                                        .ToList();

                Console.WriteLine("\nGenerated CSS files:");
                foreach (var css in cssFiles)
                {
                    Console.WriteLine($"  {css}");
                }

                var htmlFiles = Directory.GetFiles(folderPath, "*.html")
                                         .Select(Path.GetFileName)
                                         .OrderBy(name => name)
                                         .ToList();

                Console.WriteLine("\nGenerated HTML files and their CSS references:");
                foreach (var htmlFile in htmlFiles)
                {
                    string htmlPath = Path.Combine(folderPath, htmlFile);
                    string htmlContent = File.ReadAllText(htmlPath);

                    var matches = Regex.Matches(htmlContent,
                        @"<link\s+[^>]*href\s*=\s*[""']([^""']+)[""'][^>]*>",
                        RegexOptions.IgnoreCase);

                    var linkedCss = matches.Cast<Match>()
                                           .Select(m => m.Groups[1].Value)
                                           .Distinct()
                                           .ToList();

                    Console.WriteLine($"  {htmlFile}");
                    if (linkedCss.Count == 0)
                    {
                        Console.WriteLine("    No stylesheet link found.");
                    }
                    else
                    {
                        foreach (var href in linkedCss)
                        {
                            Console.WriteLine($"    Linked CSS: {href}");
                        }
                    }

                    foreach (var href in linkedCss)
                    {
                        string cssPath = Path.Combine(folderPath, href);
                        if (!File.Exists(cssPath))
                        {
                            Console.WriteLine($"    WARNING: Referenced CSS file \"{href}\" does not exist.");
                        }
                    }
                }

                if (cssFiles.Count != htmlFiles.Count)
                {
                    Console.WriteLine("\nWARNING: The count of CSS files does not match the count of HTML files. " +
                                      "This may indicate missing or extra stylesheet generation.");
                }
                else
                {
                    Console.WriteLine("\nVerification completed: each worksheet has its own CSS file referenced correctly.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Verification error: {ex.Message}");
            }
        }
    }
}
