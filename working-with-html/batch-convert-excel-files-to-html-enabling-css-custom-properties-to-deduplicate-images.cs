// Title: Convert multiple Excel files to HTML with embedded Base64 images using Aspose.Cells for .NET
// Common Searches: C# program to batch convert .xls and .xlsx files to HTML with Aspose.Cells | How to embed Excel worksheet images as Base64 in HTML using Aspose.Cells | Aspose.Cells HtmlSaveOptions export images as Base64 and disable external CSS | Process all Excel workbooks in a folder and save as HTML in C# | Command‑line tool for converting Excel to HTML without separate CSS files
// Tags: batch Excel to HTML conversion Aspose.Cells | Base64 image embedding in HTML output | HtmlSaveOptions disable external CSS | folder‑wide workbook processing C# | console utility bulk Excel conversion

using System;
using System.IO;
using Aspose.Cells;

namespace BatchExcelToHtml
{
    // A C# console application scans a specified input folder for .xls, .xlsx, and .xlsm workbooks, loads each with Aspose.Cells, and saves them as HTML files. HtmlSaveOptions are configured to embed worksheet images as Base64 strings, suppress external CSS files, and optionally retain grid lines, writing the resulting HTML files to an output directory.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories
            string inputDir;
            string outputDir;

            if (args.Length >= 2)
            {
                inputDir = args[0];
                outputDir = args[1];
            }
            else
            {
                // Default directories relative to the executable location
                string exePath = AppDomain.CurrentDomain.BaseDirectory;
                inputDir = Path.Combine(exePath, "InputExcel");
                outputDir = Path.Combine(exePath, "OutputHtml");
                Console.WriteLine("Usage: BatchExcelToHtml <inputFolder> <outputFolder>");
                Console.WriteLine("No arguments supplied. Using default folders:");
                Console.WriteLine($"  Input : {inputDir}");
                Console.WriteLine($"  Output: {outputDir}");
            }

            // Validate input directory
            if (!Directory.Exists(inputDir))
            {
                Console.WriteLine($"Error: Input directory does not exist: {inputDir}");
                return;
            }

            // Ensure output directory exists
            Directory.CreateDirectory(outputDir);

            // Get all Excel files (including .xls, .xlsx, .xlsm)
            string[] excelFiles = Directory.GetFiles(inputDir, "*.*", SearchOption.TopDirectoryOnly);
            var supportedExtensions = new[] { ".xls", ".xlsx", ".xlsm" };
            int processedCount = 0;

            foreach (string filePath in excelFiles)
            {
                string ext = Path.GetExtension(filePath);
                // Case‑insensitive check for supported extensions
                bool isSupported = Array.Exists(supportedExtensions,
                    e => e.Equals(ext, StringComparison.OrdinalIgnoreCase));

                if (!isSupported)
                {
                    // Skip non‑Excel files
                    continue;
                }

                // Ensure the file actually exists before attempting to load
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Warning: File not found (skipped): {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Configure HTML save options
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        // Export images as Base64 strings embedded directly in the HTML.
                        ExportImagesAsBase64 = true,

                        // Keep the HTML tidy by not creating separate CSS files.
                        ExportWorksheetCSSSeparately = false,

                        // Export grid lines if desired (set to false to reduce size).
                        ExportGridLines = true
                    };

                    // Determine output HTML file path
                    string htmlFileName = Path.GetFileNameWithoutExtension(filePath) + ".html";
                    string htmlFilePath = Path.Combine(outputDir, htmlFileName);

                    // Save as HTML
                    workbook.Save(htmlFilePath, htmlOptions);

                    Console.WriteLine($"Saved HTML: {htmlFileName}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process {Path.GetFileName(filePath)}. Error: {ex.Message}");
                }
            }

            Console.WriteLine($"Batch conversion completed. {processedCount} file(s) processed.");
        }
    }
}
