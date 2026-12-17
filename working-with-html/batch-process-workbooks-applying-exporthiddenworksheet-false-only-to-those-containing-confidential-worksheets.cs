// Title: Batch convert Excel workbooks to HTML in C# with Aspose.Cells, disabling hidden worksheet export for confidential sheets
// Common Searches: C# batch convert multiple Excel files to HTML using Aspose.Cells and skip hidden sheets for confidential worksheets | How to set ExportHiddenWorksheet false only when a workbook contains a sheet named confidential in Aspose.Cells | Aspose.Cells HTML export hide confidential worksheets while processing a folder of Excel files | Programmatically detect confidential worksheets and export to HTML without hidden sheets in .NET | Bulk Excel to HTML conversion with conditional ExportHiddenWorksheet option in Aspose.Cells
// Tags: batch Excel to HTML conversion Aspose.Cells | conditional ExportHiddenWorksheet setting | detect confidential worksheet names C# | hide hidden worksheets during HTML export | process multiple workbooks programmatically

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsBatchExport
{
    // The C# program scans a specified input folder for Excel files, loads each workbook with Aspose.Cells, checks for worksheets whose names contain the word "confidential", and saves the workbook as an HTML file. If a confidential sheet is found, HtmlSaveOptions are used with ExportHiddenWorksheet set to false; otherwise the default HTML save format is applied. The tool logs processed files, errors, and the output directory.
    class Program
    {
        /// <param name="args">
        /// args[0] – optional input folder path (defaults to "./Input")
        /// args[1] – optional output folder path (defaults to "./Output")
        /// </param>
        static void Main(string[] args)
        {
            // Resolve input and output directories
            string inputFolder = args.Length > 0
                ? args[0]
                : Path.Combine(Directory.GetCurrentDirectory(), "Input");
            string outputFolder = args.Length > 1
                ? args[1]
                : Path.Combine(Directory.GetCurrentDirectory(), "Output");

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure the output directory exists
            Directory.CreateDirectory(outputFolder);

            // Supported Excel extensions
            string[] extensions = new[] { ".xlsx", ".xls", ".xlsm", ".xlsb", ".csv", ".ods" };

            string[] files = Directory.GetFiles(inputFolder);
            int processedCount = 0;
            int errorCount = 0;

            foreach (string filePath in files)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                {
                    // Skip non‑Excel files
                    continue;
                }

                // Extra safety: verify the file still exists
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"File not found (skipped): {filePath}");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Determine whether the workbook contains a confidential worksheet
                    bool containsConfidential = false;
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        if (ws.Name.IndexOf("confidential", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            containsConfidential = true;
                            break;
                        }
                    }

                    // Prepare output HTML file name
                    string outputFileName = Path.GetFileNameWithoutExtension(filePath) + ".html";
                    string outputPath = Path.Combine(outputFolder, outputFileName);

                    if (containsConfidential)
                    {
                        // Use HtmlSaveOptions to control hidden worksheet export
                        HtmlSaveOptions htmlOptions = new HtmlSaveOptions();
                        htmlOptions.ExportHiddenWorksheet = false;

                        workbook.Save(outputPath, htmlOptions);
                        Console.WriteLine($"Saved (ExportHiddenWorksheet = false) to: {outputPath}");
                    }
                    else
                    {
                        // Default export (hidden worksheets are exported)
                        workbook.Save(outputPath, SaveFormat.Html);
                        Console.WriteLine($"Saved (default ExportHiddenWorksheet) to: {outputPath}");
                    }

                    processedCount++;
                }
                catch (Exception ex)
                {
                    errorCount++;
                    Console.WriteLine($"ERROR processing file '{filePath}': {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Batch processing completed. Files processed: {processedCount}, Errors: {errorCount}");
            Console.WriteLine($"Output folder: {outputFolder}");
        }
    }
}
