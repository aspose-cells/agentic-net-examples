// Title: Batch convert multiple Excel workbooks to HTML with individual default fonts using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells batch export Excel files to HTML with a specific default font per workbook | How to set HtmlSaveOptions.DefaultFontName for each workbook during bulk conversion with Aspose.Cells | Programmatically convert a folder of .xlsx files to HTML and apply custom fonts in .NET | Aspose.Cells convert multiple workbooks to HTML while assigning different default fonts automatically | Sample code for batch converting Excel to HTML with per‑file font settings in C#
// Tags: batch Excel to HTML conversion Aspose.Cells | HtmlSaveOptions DefaultFontName per workbook | C# Aspose.Cells HTML export custom font | multiple workbook HTML export with font mapping | Aspose.Cells folder processing .xlsx to .html

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace BatchHtmlExport
{
    // The example scans an input directory for .xlsx files, looks up each workbook name in a dictionary to select a specific default font (using Verdana as a fallback), loads the workbook with Aspose.Cells, configures HtmlSaveOptions.DefaultFontName accordingly, and saves each workbook as an HTML file in an output folder, logging successes and handling errors without stopping the batch.
    class Program
    {
        static void Main(string[] args)
        {
            // Define the folder that contains the source workbooks.
            // Adjust these paths as needed for your environment.
            string inputFolder = Path.Combine(Directory.GetCurrentDirectory(), "InputWorkbooks");
            string outputFolder = Path.Combine(Directory.GetCurrentDirectory(), "HtmlOutputs");

            // Ensure the output directory exists.
            Directory.CreateDirectory(outputFolder);

            // Map each workbook file name (without extension) to the desired default font.
            // Add or modify entries to suit your batch requirements.
            var workbookFontMap = new Dictionary<string, string>(StringComparer.OrdinalIgnoreCase)
            {
                { "ReportQ1", "Arial" },
                { "Financials2023", "Times New Roman" },
                { "InventoryList", "Calibri" },
                // Add more mappings as needed.
            };

            // Get all Excel files in the input folder.
            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in '{inputFolder}'.");
                return;
            }

            foreach (string workbookPath in workbookFiles)
            {
                try
                {
                    // Determine the base file name (without extension) to look up the font.
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(workbookPath);

                    // Choose the default font; fall back to a generic font if not specified.
                    string defaultFont;
                    if (!workbookFontMap.TryGetValue(fileNameWithoutExt, out defaultFont))
                    {
                        defaultFont = "Verdana"; // fallback font
                        Console.WriteLine($"No specific font defined for '{fileNameWithoutExt}'. Using fallback font '{defaultFont}'.");
                    }

                    // Load the workbook.
                    Workbook workbook = new Workbook(workbookPath);

                    // Configure HTML save options.
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        // Set the default font that will be used for cells without an explicit font.
                        DefaultFontName = defaultFont,

                        // Optional: you can tweak additional options here.
                        ExportGridLines = true,
                        ExportImagesAsBase64 = true,
                        ExportWorksheetCSSSeparately = false
                    };

                    // Build the output HTML file path.
                    string outputHtmlPath = Path.Combine(outputFolder, $"{fileNameWithoutExt}.html");

                    // Save the workbook as HTML using the configured options.
                    workbook.Save(outputHtmlPath, htmlOptions);

                    Console.WriteLine($"Successfully exported '{fileNameWithoutExt}.xlsx' to HTML with default font '{defaultFont}'.");
                }
                catch (Exception ex)
                {
                    // Report the error but continue processing other files.
                    Console.WriteLine($"Error processing file '{workbookPath}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}
