// Title: Convert a folder of Excel workbooks to single‑file HTML with Aspose.Cells for .NET while disabling CSS generation
// Common Searches: C# batch convert Excel .xlsx files to HTML using Aspose.Cells without creating separate CSS files | How to export Excel worksheets to a single HTML file with embedded images in Aspose.Cells .NET | Aspose.Cells HtmlSaveOptions disable worksheet CSS and embed images as Base64 for bulk conversion | Convert multiple Excel workbooks to HTML in a loop with Aspose.Cells C# console app | Save Excel as HTML without external CSS using Aspose.Cells in a .NET project
// Tags: batch Excel to HTML Aspose.Cells | disable worksheet CSS HtmlSaveOptions | embed images Base64 Aspose.Cells HTML export | process Excel files from directory C# | single-file HTML output from Excel workbook

using System;
using System.IO;
using Aspose.Cells;

namespace BatchExcelToHtml
{
    // The example reads all .xlsx, .xls, and .xlsm files from a source directory, loads each workbook with Aspose.Cells, and saves it as a single HTML file in a destination folder. HtmlSaveOptions are configured to suppress separate CSS generation (ExportWorksheetCSSSeparately = false) and embed images as Base64 (ExportImagesAsBase64 = true), producing lightweight, self‑contained HTML files for batch conversion.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line arguments:
        ///   args[0] – path to the source folder containing Excel files (default: "./input")
        ///   args[1] – path to the destination folder for HTML files (default: "./output")
        /// </param>
        static void Main(string[] args)
        {
            // Resolve source and destination directories
            string sourceDir = args.Length > 0 ? args[0] : Path.Combine(Directory.GetCurrentDirectory(), "input");
            string destDir   = args.Length > 1 ? args[1] : Path.Combine(Directory.GetCurrentDirectory(), "output");

            Console.WriteLine($"Source directory : {sourceDir}");
            Console.WriteLine($"Destination directory : {destDir}");

            // Validate source directory
            if (!Directory.Exists(sourceDir))
            {
                Console.Error.WriteLine($"Error: Source directory does not exist – {sourceDir}");
                return;
            }

            // Ensure destination directory exists
            Directory.CreateDirectory(destDir);

            // Prepare HTML save options with CSS disabled
            HtmlSaveOptions htmlOptions = new HtmlSaveOptions
            {
                // Do not generate a separate CSS file per worksheet
                ExportWorksheetCSSSeparately = false,

                // Embed images as Base64 to keep a single HTML file
                ExportImagesAsBase64 = true
            };

            // Process each Excel file in the source directory
            string[] excelFiles = Directory.GetFiles(sourceDir, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;

            foreach (string filePath in excelFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension != ".xlsx" && extension != ".xls" && extension != ".xlsm")
                {
                    // Skip non‑Excel files
                    continue;
                }

                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"File not found: {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Converting: {Path.GetFileName(filePath)}");

                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Build output HTML file path (same base name, .html extension)
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".html";
                    string outputPath = Path.Combine(destDir, outputFileName);

                    // Save as HTML using the configured options
                    workbook.Save(outputPath, htmlOptions);

                    Console.WriteLine($"Saved HTML: {outputFileName}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to convert '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine($"Batch conversion completed. {processedCount} file(s) processed.");
        }
    }
}
