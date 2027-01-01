// Title: Convert a folder of HTML files to PDF in parallel with up to 50 concurrent tasks using Aspose.Cells for .NET
// Common Searches: c# Aspose.Cells convert multiple html files to pdf in parallel | how to run 50 simultaneous html to pdf conversions with Aspose.Cells | batch html to pdf conversion using Parallel.ForEach and Aspose.Cells | Aspose.Cells load html workbook and save as pdf with PdfA1b compliance | parallel processing of html files to pdf in .net core using Aspose.Cells | example code for multithreaded html to pdf conversion with Aspose.Cells
// Tags: Aspose.Cells high-throughput html to pdf | C# parallel task batch conversion | LoadOptions Html format Aspose.Cells | PdfSaveOptions PdfA1b compliance | maxdegreeofparallelism 50 .net tasks | multithreaded conversion using Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HtmlToPdfBatch
{
    // The program scans a specified input directory for .html and .htm files, then uses Parallel.ForEach with MaxDegreeOfParallelism set to 50 to load each HTML file into an Aspose.Cells Workbook via LoadOptions(LoadFormat.Html) and saves it as a PDF using PdfSaveOptions (PdfA1b compliance, one page per sheet). Converted PDFs are written to a designated output folder, enabling high‑throughput batch conversion of up to fifty files simultaneously.
    class Program
    {
        // Adjust these paths as needed
        private const string InputFolder = @"C:\HtmlInput";
        private const string OutputFolder = @"C:\PdfOutput";

        static void Main(string[] args)
        {
            try
            {
                // Validate input folder
                if (!Directory.Exists(InputFolder))
                {
                    Console.Error.WriteLine($"Input folder does not exist: {InputFolder}");
                    return;
                }

                // Ensure output folder exists
                Directory.CreateDirectory(OutputFolder);

                // Gather all HTML files (including .htm)
                string[] htmlFiles = Directory.GetFiles(InputFolder, "*.*", SearchOption.TopDirectoryOnly);
                List<string> filesToProcess = new List<string>();
                foreach (var file in htmlFiles)
                {
                    string ext = Path.GetExtension(file).ToLowerInvariant();
                    if (ext == ".html" || ext == ".htm")
                        filesToProcess.Add(file);
                }

                if (filesToProcess.Count == 0)
                {
                    Console.WriteLine("No HTML files found to process.");
                    return;
                }

                Console.WriteLine($"Found {filesToProcess.Count} HTML file(s). Starting conversion with up to 50 parallel tasks...");

                // Set up parallel options
                ParallelOptions parallelOptions = new ParallelOptions
                {
                    MaxDegreeOfParallelism = 50
                };

                // Process files in parallel
                Parallel.ForEach(filesToProcess, parallelOptions, htmlPath =>
                {
                    try
                    {
                        string fileNameWithoutExt = Path.GetFileNameWithoutExtension(htmlPath);
                        string pdfPath = Path.Combine(OutputFolder, fileNameWithoutExt + ".pdf");

                        // Load HTML into a workbook
                        LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
                        using (Workbook workbook = new Workbook(htmlPath, loadOptions))
                        {
                            // Optional: customize PDF save options
                            PdfSaveOptions pdfOptions = new PdfSaveOptions
                            {
                                // Example customizations (adjust as needed)
                                Compliance = PdfCompliance.PdfA1b,
                                OnePagePerSheet = true
                            };

                            // Save as PDF
                            workbook.Save(pdfPath, pdfOptions);
                        }

                        Console.WriteLine($"[SUCCESS] Converted: {Path.GetFileName(htmlPath)} -> {Path.GetFileName(pdfPath)}");
                    }
                    catch (Exception ex)
                    {
                        Console.Error.WriteLine($"[ERROR] Failed to convert '{Path.GetFileName(htmlPath)}': {ex.Message}");
                    }
                });

                Console.WriteLine("Batch conversion completed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Fatal error: {ex.Message}");
            }
        }
    }
}
