// Title: Batch convert Excel workbooks to HTML with hidden worksheets using Aspose.Cells for .NET
// Common Searches: c# console app bulk convert all Excel files in a folder to HTML with hidden sheets using Aspose.Cells | how to export hidden worksheets to HTML for multiple workbooks with Aspose.Cells .NET | Aspose.Cells example for converting a directory of workbooks to HTML preserving grid lines | convert a folder of .xlsx files to HTML including hidden sheets in C# | automate Excel to HTML conversion with hidden worksheets using Aspose.Cells library
// Tags: Aspose.Cells batch HTML conversion | ExportHiddenWorksheet HtmlSaveOptions | Excel to HTML conversion C# | include hidden worksheets Aspose.Cells | process multiple workbooks Aspose.Cells | save workbook as HTML with grid lines

using System;
using System.IO;
using Aspose.Cells;

namespace BatchExcelToHtml
{
    // A C# console program that scans a specified input directory for Excel files, loads each workbook with Aspose.Cells, configures HtmlSaveOptions to include hidden worksheets, export the entire workbook, and retain grid lines and headings, then saves each workbook as an HTML file in an output folder while reporting success and error counts.
    class Program
    {
        static int Main(string[] args)
        {
            // Determine input and output directories.
            // If arguments are not provided, use default folders relative to the executable.
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Output");

            Console.WriteLine($"Input folder: {inputFolder}");
            Console.WriteLine($"Output folder: {outputFolder}");

            // Validate input folder.
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return 1;
            }

            // Ensure output folder exists.
            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: Could not create output folder '{outputFolder}'. {ex.Message}");
                return 1;
            }

            // Supported Excel extensions.
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };
            string[] files = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;
            int errorCount = 0;

            foreach (string filePath in files)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                {
                    // Skip non‑Excel files.
                    continue;
                }

                string fileName = Path.GetFileName(filePath);
                Console.WriteLine($"Processing: {fileName}");

                // Verify the file exists before attempting to load.
                if (!File.Exists(filePath))
                {
                    Console.Error.WriteLine($"Error: File not found '{filePath}'.");
                    errorCount++;
                    continue;
                }

                try
                {
                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // Configure HTML save options.
                    HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                    {
                        // Include hidden worksheets in the output.
                        ExportHiddenWorksheet = true,

                        // Export the whole workbook (not only the active sheet).
                        ExportActiveWorksheetOnly = false,

                        // Export grid lines and headings for a more faithful representation.
                        ExportGridLines = true,
                        ExportHeadings = true
                    };

                    // Build output file path.
                    string outputFilePath = Path.Combine(
                        outputFolder,
                        Path.GetFileNameWithoutExtension(filePath) + ".html");

                    // Save as HTML.
                    workbook.Save(outputFilePath, htmlOptions);

                    Console.WriteLine($"Saved HTML: {Path.GetFileName(outputFilePath)}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to convert '{fileName}': {ex.Message}");
                    errorCount++;
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Batch conversion completed. Successfully processed: {processedCount}, Errors: {errorCount}");
            return errorCount == 0 ? 0 : 1;
        }
    }
}
