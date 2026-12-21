// Title: Convert multiple Excel workbooks to PDF with per‑file progress reporting using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells batch convert Excel to PDF with progress callback | How to report page rendering percentage during Excel to PDF conversion using Aspose.Cells | Implement IPageSavingCallback for per‑file progress in Aspose.Cells PDF export | Aspose.Cells PdfSaveOptions page saving callback example for multiple workbooks | Track conversion progress of each Excel file when saving as PDF in C#
// Tags: Aspose.Cells batch PDF export | IPageSavingCallback implementation | PdfSaveOptions page callback | C# Excel to PDF progress tracking | multiple workbook conversion Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchConversionWithProgress
{
    // Callback implementation to report progress per file based on page saving events
    // The sample scans a folder for .xlsx, .xls, and .csv files, loads each workbook with Aspose.Cells, and saves it as a PDF using PdfSaveOptions that include a custom IPageSavingCallback. The callback captures the total page count, logs start and completion messages, and reports the percentage of pages rendered after each page is saved, providing per‑file progress feedback during batch conversion.
    public class PageProgressCallback : IPageSavingCallback
    {
        private readonly string _fileName;
        private int _totalPages = -1;
        private int _processedPages = 0;

        public PageProgressCallback(string fileName)
        {
            _fileName = fileName;
        }

        // Called when a page starts saving
        public void PageStartSaving(PageStartSavingArgs args)
        {
            // Capture total page count the first time this method is invoked
            if (_totalPages < 0)
            {
                _totalPages = args.PageCount;
                if (_totalPages == 0)
                {
                    Console.WriteLine($"[{_fileName}] No pages to render.");
                }
                else
                {
                    Console.WriteLine($"[{_fileName}] Rendering started. Total pages: {_totalPages}");
                }
            }

            // Optionally you can skip pages by setting args.IsToOutput = false;
        }

        // Called when a page finishes saving
        public void PageEndSaving(PageEndSavingArgs args)
        {
            if (_totalPages <= 0) return; // nothing to report

            _processedPages++;

            // Compute percentage (rounded to whole number)
            int percent = (int)Math.Round((_processedPages / (double)_totalPages) * 100);
            Console.WriteLine($"[{_fileName}] Page {args.PageIndex + 1}/{_totalPages} saved. Progress: {percent}%");

            // If this was the last page, report completion
            if (_processedPages == _totalPages)
            {
                Console.WriteLine($"[{_fileName}] Rendering completed.");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories
            string inputFolder = args.Length > 0
                ? args[0]
                : Path.Combine(Directory.GetCurrentDirectory(), "Input");

            string outputFolder = args.Length > 1
                ? args[1]
                : Path.Combine(Directory.GetCurrentDirectory(), "Output");

            // Ensure output directory exists
            Directory.CreateDirectory(outputFolder);

            // Verify input directory exists; if not, inform the user and exit gracefully
            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                Console.WriteLine("Create the folder and place Excel files to be processed.");
                return;
            }

            // Get all Excel files in the input folder (xlsx, xls, csv)
            string[] excelFiles;
            try
            {
                excelFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error accessing input folder: {ex.Message}");
                return;
            }

            if (excelFiles.Length == 0)
            {
                Console.WriteLine("No files found in the input folder.");
                return;
            }

            foreach (string filePath in excelFiles)
            {
                string extension = Path.GetExtension(filePath).ToLowerInvariant();
                if (extension != ".xlsx" && extension != ".xls" && extension != ".csv")
                {
                    // Skip unsupported files
                    continue;
                }

                string fileName = Path.GetFileName(filePath);
                Console.WriteLine($"Processing file: {fileName}");

                try
                {
                    // Verify the file exists before loading
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"File not found: {filePath}");
                        continue;
                    }

                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Prepare PDF save options with our progress callback
                    PdfSaveOptions saveOptions = new PdfSaveOptions
                    {
                        PageSavingCallback = new PageProgressCallback(fileName)
                    };

                    // Determine output file path (same name, .pdf extension)
                    string outputFilePath = Path.Combine(outputFolder,
                        Path.GetFileNameWithoutExtension(fileName) + ".pdf");

                    // Save workbook to PDF; the callback will be invoked for each page
                    workbook.Save(outputFilePath, saveOptions);

                    Console.WriteLine($"File saved: {outputFilePath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing {fileName}: {ex.Message}");
                }

                Console.WriteLine(new string('-', 60));
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}
