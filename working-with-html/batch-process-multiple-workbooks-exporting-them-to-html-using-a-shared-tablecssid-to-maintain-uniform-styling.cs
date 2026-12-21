// Title: Batch convert Excel workbooks to HTML with a shared TableCssId using Aspose.Cells for .NET
// Common Searches: how to batch convert .xlsx files to HTML with a common CSS id using Aspose.Cells C# | Aspose.Cells export multiple workbooks to HTML with uniform table styling | C# program to process a folder of Excel files and save them as HTML using shared TableCssId | set HtmlSaveOptions.TableCssId for batch HTML export of Excel workbooks in Aspose.Cells | convert all Excel files in a directory to HTML with same table CSS class Aspose.Cells .NET
// Tags: Aspose.Cells batch HTML export | HtmlSaveOptions TableCssId | Excel to HTML conversion C# | shared table CSS id Aspose.Cells | process multiple workbooks Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace BatchHtmlExport
{
    // This C# console app scans a specified input folder for supported Excel files, loads each workbook with Aspose.Cells, configures HtmlSaveOptions to use a common TableCssId ("shared-table"), disables per‑worksheet CSS blocks, optionally includes gridlines, and saves each workbook as an HTML file in an output folder, reporting the number of successful and failed conversions.
    class Program
    {
        /// <param name="args">
        /// args[0] - input directory containing workbook files (optional, defaults to "Input").
        /// args[1] - output directory for generated HTML files (optional, defaults to "Output").
        /// </param>
        static void Main(string[] args)
        {
            // Resolve input and output directories
            string inputDir = args.Length > 0 ? args[0] : "Input";
            string outputDir = args.Length > 1 ? args[1] : "Output";

            // Validate input directory
            if (!Directory.Exists(inputDir))
            {
                Console.WriteLine($"Input directory '{inputDir}' does not exist.");
                return;
            }

            // Ensure output directory exists
            Directory.CreateDirectory(outputDir);

            // Supported workbook extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsb", ".xlsm", ".csv" };

            // Gather all workbook files
            var workbookFiles = Directory.GetFiles(inputDir, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;
            int failedCount = 0;

            foreach (var filePath in workbookFiles)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                {
                    // Skip unsupported files
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing '{Path.GetFileName(filePath)}'...");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Configure HTML save options
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        // Use a shared CSS id for all tables to keep styling uniform
                        TableCssId = "shared-table",

                        // Export a single CSS block for the whole workbook (not per worksheet)
                        ExportWorksheetCSSSeparately = false,

                        // Optional: keep gridlines, set to true if desired
                        ExportGridLines = true
                    };

                    // Determine output HTML file path
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".html";
                    string outputPath = Path.Combine(outputDir, outputFileName);

                    // Save as HTML
                    workbook.Save(outputPath, htmlOptions);

                    Console.WriteLine($"Saved HTML to '{outputPath}'.");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process '{Path.GetFileName(filePath)}': {ex.Message}");
                    failedCount++;
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Batch processing completed. Success: {processedCount}, Failed: {failedCount}");
        }
    }
}
