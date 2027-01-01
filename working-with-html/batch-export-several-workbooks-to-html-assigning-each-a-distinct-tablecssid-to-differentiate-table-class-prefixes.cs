// Title: Export multiple Excel workbooks to separate HTML files with distinct TableCssId values using Aspose.Cells for .NET (C#)
// Common Searches: c# Aspose.Cells batch convert Excel files to HTML with unique TableCssId | how to set different TableCssId for each workbook when exporting to HTML using Aspose.Cells | export all .xlsx files in a folder to HTML and assign custom CSS class prefixes in C# | Aspose.Cells HtmlSaveOptions TableCssId per workbook example | C# script to create HTML output folder and convert multiple Excel workbooks with distinct table CSS ids
// Tags: batch Excel to HTML conversion Aspose.Cells | HtmlSaveOptions TableCssId C# | export multiple workbooks as HTML Aspose.Cells | unique table CSS class prefix per workbook | C# folder based Excel HTML export

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace BatchHtmlExport
{
    // The C# program scans a given directory for Excel files (xlsx, xls, xlsb, csv), creates an "HtmlExport" subfolder, and iteratively loads each workbook with Aspose.Cells. For each workbook it configures HtmlSaveOptions, assigning a distinct TableCssId (e.g., "table-1", "table-2") to generate unique CSS class prefixes, then saves the workbook as an HTML file in the output folder while logging success or errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine source folder
            string sourceFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Error: The folder \"{sourceFolder}\" does not exist.");
                return;
            }

            // Prepare output folder
            string outputFolder = Path.Combine(sourceFolder, "HtmlExport");
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create output directory \"{outputFolder}\": {ex.Message}");
                return;
            }

            // Gather all Excel files (xlsx, xls, xlsb, csv)
            string[] extensions = new[] { "*.xlsx", "*.xls", "*.xlsb", "*.csv" };
            List<string> workbookFiles = new List<string>();
            foreach (var ext in extensions)
            {
                try
                {
                    workbookFiles.AddRange(Directory.GetFiles(sourceFolder, ext, SearchOption.TopDirectoryOnly));
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error while searching for files with pattern \"{ext}\": {ex.Message}");
                }
            }

            if (workbookFiles.Count == 0)
            {
                Console.WriteLine($"No Excel workbooks found in \"{sourceFolder}\".");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Count} workbook(s). Starting export...");

            int counter = 1;
            foreach (string workbookPath in workbookFiles)
            {
                try
                {
                    // Load workbook
                    Workbook wb = new Workbook(workbookPath);

                    // Configure HTML save options
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        // Assign a distinct TableCssId for each workbook.
                        // This property controls the CSS class prefix used for tables.
                        // Example: "table-1", "table-2", etc.
                        TableCssId = $"table-{counter}",

                        // Optional: keep the HTML tidy and self‑contained.
                        ExportImagesAsBase64 = true,
                        ExportWorksheetCSSSeparately = false,
                        ExportHiddenWorksheet = true,
                        ExportActiveWorksheetOnly = false
                    };

                    // Build output file name
                    string fileNameWithoutExt = Path.GetFileNameWithoutExtension(workbookPath);
                    string htmlFileName = $"{fileNameWithoutExt}.html";
                    string htmlOutputPath = Path.Combine(outputFolder, htmlFileName);

                    // Save as HTML
                    wb.Save(htmlOutputPath, htmlOptions);

                    Console.WriteLine($"[{counter}] Exported \"{Path.GetFileName(workbookPath)}\" -> \"{htmlFileName}\" with TableCssId=\"{htmlOptions.TableCssId}\"");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[{counter}] Failed to export \"{Path.GetFileName(workbookPath)}\": {ex.Message}");
                }

                counter++;
            }

            Console.WriteLine("Batch export completed.");
        }
    }
}
