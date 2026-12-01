// Title: C# program to extract Excel workbooks from a ZIP file and convert each to HTML with Aspose.Cells
// Common Searches: C# extract .xlsx files from zip and save as HTML using Aspose.Cells | How to batch convert Excel files inside a zip archive to HTML in .NET | Aspose.Cells example for reading Excel from MemoryStream and exporting to HTML | Processing ZipArchive entries with Aspose.Cells to generate HTML reports | Convert multiple Excel worksheets from a compressed archive to HTML files programmatically
// Tags: Aspose.Cells Excel to HTML conversion | C# ZipArchive extract Excel files | Workbook.Save with HtmlSaveOptions | MemoryStream workbook loading Aspose.Cells | Batch processing multiple Excel workbooks | Export images as Base64 in HTML output

using System;
using System.IO;
using System.IO.Compression;
using System.Collections.Generic;
using Aspose.Cells;

namespace ExcelZipToHtml
{
    // The C# utility opens a ZIP archive, iterates through its entries, extracts each Excel workbook (.xls, .xlsx, .xlsm, .xlsb) into a MemoryStream, loads it with Aspose.Cells Workbook, and saves it as an HTML file using HtmlSaveOptions that embed images as Base64 and preserve grid lines.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: ExcelZipToHtml <zipFilePath> [outputDirectory]");
                return;
            }

            string zipPath = args[0];
            string outputDir = args.Length == 2 ? args[1] : Directory.GetCurrentDirectory();

            if (!File.Exists(zipPath))
            {
                Console.WriteLine($"Error: Zip file not found at '{zipPath}'.");
                return;
            }

            try
            {
                Directory.CreateDirectory(outputDir);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Unable to create output directory '{outputDir}'. {ex.Message}");
                return;
            }

            // Supported Excel extensions
            HashSet<string> excelExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                ".xls", ".xlsx", ".xlsm", ".xlsb"
            };

            int processedCount = 0;
            int errorCount = 0;

            using (FileStream zipFileStream = new FileStream(zipPath, FileMode.Open, FileAccess.Read))
            using (ZipArchive archive = new ZipArchive(zipFileStream, ZipArchiveMode.Read))
            {
                foreach (ZipArchiveEntry entry in archive.Entries)
                {
                    if (string.IsNullOrEmpty(entry.Name))
                    {
                        // Skip directory entries
                        continue;
                    }

                    string ext = Path.GetExtension(entry.Name);
                    if (!excelExtensions.Contains(ext))
                    {
                        // Not an Excel file; skip
                        continue;
                    }

                    Console.WriteLine($"Processing '{entry.FullName}'...");

                    try
                    {
                        // Extract entry to a memory stream
                        using (MemoryStream excelStream = new MemoryStream())
                        {
                            using (Stream entryStream = entry.Open())
                            {
                                entryStream.CopyTo(excelStream);
                            }

                            excelStream.Position = 0; // Reset stream position

                            // Load workbook from stream
                            Workbook workbook = new Workbook(excelStream);

                            // Prepare HTML save options (optional customization)
                            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                            {
                                ExportImagesAsBase64 = true,
                                ExportGridLines = true,
                                ExportActiveWorksheetOnly = false
                            };

                            // Determine output HTML file path
                            string htmlFileName = Path.GetFileNameWithoutExtension(entry.Name) + ".html";
                            string htmlFilePath = Path.Combine(outputDir, htmlFileName);

                            // Save as HTML
                            workbook.Save(htmlFilePath, htmlOptions);

                            Console.WriteLine($"Saved HTML to '{htmlFilePath}'.");
                            processedCount++;
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing '{entry.FullName}': {ex.Message}");
                        errorCount++;
                    }
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Processing complete. Successfully converted: {processedCount}, Errors: {errorCount}");
        }
    }
}
