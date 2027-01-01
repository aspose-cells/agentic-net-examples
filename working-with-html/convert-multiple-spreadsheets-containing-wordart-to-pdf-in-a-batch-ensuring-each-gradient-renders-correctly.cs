// Title: Convert a batch of Excel files with WordArt to PDF/A‑1b using Aspose.Cells C# while preserving gradient fills
// Common Searches: c# batch convert excel worksheets containing WordArt to pdf with Aspose.Cells | how to preserve WordArt gradient colors when saving Excel as PDF using Aspose.Cells | process multiple .xlsx and .xls files to PDF/A-1b in a folder with Aspose.Cells | detect WordArt shapes in a workbook before converting to PDF in C# | Aspose.Cells PdfSaveOptions OnePagePerSheet false example for batch conversion | convert Excel files to PDF in bulk with gradient rendering for WordArt
// Tags: batch Excel to PDF conversion Aspose.Cells | WordArt gradient rendering PDF Aspose.Cells | PdfSaveOptions PDF/A-1b compliance C# | detect WordArt shapes workbook Aspose.Cells | process multiple .xlsx and .xls files programmatically | OnePagePerSheet false PDF layout Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // Required for Shape

namespace WordArtBatchPdfConverter
{
    // The C# utility scans a specified input folder for .xlsx and .xls workbooks, loads each with Aspose.Cells, optionally checks for WordArt shapes, configures PdfSaveOptions for PDF/A‑1b compliance and original layout, and saves each workbook as a PDF in an output folder, preserving WordArt gradient fills and handling errors per file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            // If arguments are supplied, use them; otherwise use default folders relative to the executable.
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "InputSpreadsheets");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "OutputPdfs");

            Console.WriteLine($"Input folder:  {inputFolder}");
            Console.WriteLine($"Output folder: {outputFolder}");

            // Validate input folder.
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists.
            Directory.CreateDirectory(outputFolder);

            // Get all Excel files (both .xlsx and .xls) in the input folder.
            string[] excelFiles = Directory.GetFiles(inputFolder, "*.xlsx");
            string[] legacyExcelFiles = Directory.GetFiles(inputFolder, "*.xls");
            string[] allFiles = new string[excelFiles.Length + legacyExcelFiles.Length];
            excelFiles.CopyTo(allFiles, 0);
            legacyExcelFiles.CopyTo(allFiles, excelFiles.Length);

            if (allFiles.Length == 0)
            {
                Console.WriteLine("No Excel files found to process.");
                return;
            }

            // Configure PDF save options.
            // Gradient rendering for WordArt is handled automatically in recent versions.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Use PDF/A-1b compliance for better portability (optional).
                Compliance = PdfCompliance.PdfA1b,

                // Keep each worksheet on its own page only if you want; false preserves original layout.
                OnePagePerSheet = false
            };

            int processedCount = 0;
            foreach (string filePath in allFiles)
            {
                try
                {
                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");

                    // Verify the file exists before loading.
                    if (!File.Exists(filePath))
                    {
                        Console.Error.WriteLine($"File not found: {filePath}");
                        continue;
                    }

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // OPTIONAL: Verify that the workbook actually contains WordArt.
                    // This is not required for conversion but demonstrates usage of the IsWordArt property.
                    bool containsWordArt = false;
                    foreach (Worksheet ws in workbook.Worksheets)
                    {
                        foreach (Shape shape in ws.Shapes)
                        {
                            if (shape.IsWordArt)
                            {
                                containsWordArt = true;
                                break;
                            }
                        }
                        if (containsWordArt) break;
                    }

                    if (containsWordArt)
                    {
                        Console.WriteLine("  -> WordArt detected. Gradient rendering will be applied.");
                    }
                    else
                    {
                        Console.WriteLine("  -> No WordArt found. Converting normally.");
                    }

                    // Determine output PDF path.
                    string pdfFileName = Path.GetFileNameWithoutExtension(filePath) + ".pdf";
                    string pdfOutputPath = Path.Combine(outputFolder, pdfFileName);

                    // Save as PDF using the configured options.
                    workbook.Save(pdfOutputPath, pdfOptions);

                    Console.WriteLine($"  Saved PDF: {pdfFileName}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    // Report any errors for the current file without stopping the batch.
                    Console.Error.WriteLine($"Error processing file '{filePath}': {ex.Message}");
                    Console.Error.WriteLine(ex.StackTrace);
                }
            }

            Console.WriteLine($"Batch conversion completed. {processedCount} file(s) converted successfully.");
        }
    }
}
