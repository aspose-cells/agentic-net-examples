// Title: Convert an Excel workbook to a self‑contained HTML file with functional hyperlinks using Aspose.Cells for .NET (C#)
// Common Searches: how to save an .xlsx as a single HTML page with clickable links using Aspose.Cells C# | Aspose.Cells export worksheet to HTML preserving hyperlink URLs | C# generate HTML from Excel with embedded images and inline CSS using Aspose.Cells | export only the active sheet to HTML with base64 images Aspose.Cells .NET | verify hyperlinks in HTML output after converting Excel with Aspose.Cells
// Tags: Aspose.Cells HtmlSaveOptions ExportImagesAsBase64 | export active worksheet only Aspose.Cells HTML | preserve Excel hyperlinks Aspose.Cells HTML export | self-contained HTML file from Excel C# | inline CSS and base64 images Aspose.Cells HTML

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelToHtmlExport
{
    // The example loads an existing workbook or creates one with a hyperlink, configures HtmlSaveOptions to export only the active sheet, embed CSS inline, and embed images as Base64, then saves the workbook as a single HTML file where hyperlinks remain clickable, and validates the presence of <a> tags in the output.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.html";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a sample workbook with a hyperlink
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook with a hyperlink.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    Cells cells = sheet.Cells;

                    // Sample data
                    cells["A1"].PutValue("Product");
                    cells["B1"].PutValue("Link");
                    cells["A2"].PutValue("Aspose");
                    cells["B2"].PutValue("Visit Aspose");

                    // Add a hyperlink to cell B2 (row 1, column 1)
                    sheet.Hyperlinks.Add(1, 1, 1, 1, "https://www.aspose.com");

                    // Save the sample workbook so the user can see the source file (optional)
                    workbook.Save(inputPath);
                    Console.WriteLine($"Sample workbook saved as \"{inputPath}\".");
                }

                // Configure HTML save options
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    // Export the active worksheet only (set to false to export the whole workbook)
                    ExportActiveWorksheetOnly = true,
                    // Export hidden worksheets if any (optional, true by default)
                    ExportHiddenWorksheet = true,
                    // Export CSS inline to keep a single HTML file (set false to generate separate CSS file)
                    ExportWorksheetCSSSeparately = false,
                    // Export images as Base64 strings so the HTML is self‑contained
                    ExportImagesAsBase64 = true
                    // Hyperlinks are exported by default; no explicit property needed
                };

                // Perform the export
                Console.WriteLine($"Exporting workbook to HTML file \"{outputPath}\"...");
                workbook.Save(outputPath, htmlOptions);
                Console.WriteLine("Export completed successfully.");

                // Verify that the HTML file contains an <a> tag (simple sanity check)
                if (File.Exists(outputPath))
                {
                    string htmlContent = File.ReadAllText(outputPath);
                    if (htmlContent.Contains("<a href"))
                    {
                        Console.WriteLine("Hyperlinks are present in the generated HTML.");
                    }
                    else
                    {
                        Console.WriteLine("Warning: No hyperlink tags were detected in the generated HTML.");
                    }
                }
                else
                {
                    Console.WriteLine($"Warning: Expected HTML output file \"{outputPath}\" was not found.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
