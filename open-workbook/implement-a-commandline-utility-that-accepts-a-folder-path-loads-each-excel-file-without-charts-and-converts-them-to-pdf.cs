// Title: C# command‑line utility to batch convert Excel workbooks in a folder to PDF using Aspose.Cells
// Common Searches: how to create a C# console app that converts all Excel files in a directory to PDF with Aspose.Cells | batch convert .xls and .xlsx files to PDF from command line using Aspose.Cells | Aspose.Cells C# example for converting multiple workbooks to PDF without loading charts | convert Excel workbooks to PDF in a folder programmatically with Aspose.Cells .NET | C# script to process a folder of Excel files and save each as PDF using Aspose.Cells
// Tags: Aspose.Cells batch Excel to PDF conversion | C# console Excel folder processing | Workbook.Save PDF Aspose.Cells | PdfSaveOptions OnePagePerSheet | load Excel files without charts Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExcelToPdfConverter
{
    // A console application that accepts a folder path, scans for Excel files (.xls, .xlsx, .xlsm, .xlsb), loads each workbook, recalculates formulas, and saves it as a PDF using Aspose.Cells with OnePagePerSheet enabled, while reporting successes and errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: ExcelToPdfConverter <folderPath>");
                return;
            }

            string folderPath = args[0];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Supported Excel extensions
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };

            // Find all Excel files in the folder (non‑recursive)
            string[] files = Directory.GetFiles(folderPath);
            int processedCount = 0;
            int errorCount = 0;

            foreach (string filePath in files)
            {
                if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                    continue; // Skip non‑Excel files

                // Ensure the file actually exists before attempting to load
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Skipped missing file \"{Path.GetFileName(filePath)}\".");
                    continue;
                }

                try
                {
                    Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                    // Load workbook (default loading loads all content; LoadDataOnly is not available in this version)
                    LoadOptions loadOptions = new LoadOptions();
                    Workbook workbook = new Workbook(filePath, loadOptions);

                    // Calculate formulas to ensure values are up‑to‑date
                    workbook.CalculateFormula();

                    // Prepare PDF output path
                    string pdfFileName = Path.GetFileNameWithoutExtension(filePath) + ".pdf";
                    string pdfPath = Path.Combine(folderPath, pdfFileName);

                    // Configure PDF save options (example: one page per sheet)
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        OnePagePerSheet = true
                    };

                    // Save as PDF
                    workbook.Save(pdfPath, pdfOptions);

                    Console.WriteLine($"Saved PDF to \"{pdfFileName}\".");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to convert \"{Path.GetFileName(filePath)}\": {ex.Message}");
                    errorCount++;
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Conversion completed. Successfully processed: {processedCount}, Errors: {errorCount}");
        }
    }
}
