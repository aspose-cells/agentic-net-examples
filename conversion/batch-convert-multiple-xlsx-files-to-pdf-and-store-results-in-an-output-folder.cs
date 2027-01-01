// Title: C# batch conversion of XLSX workbooks to PDF using Aspose.Cells with input and output folders
// Common Searches: C# code to convert all .xlsx files in a directory to PDF with Aspose.Cells | How to process multiple Excel workbooks and save as PDF using Aspose.Cells .NET | Batch Excel to PDF conversion with custom PdfSaveOptions in C# | Aspose.Cells example for converting a folder of XLSX files to PDF files | Command‑line C# program for bulk XLSX to PDF conversion using Aspose.Cells
// Tags: Aspose.Cells high‑volume XLSX to PDF conversion | C# PdfSaveOptions OnePagePerSheet setting | directory driven Excel to PDF export .NET | automated workbook PDF generation with Aspose.Cells | command line Excel PDF batch processing

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchXlsxToPdf
{
    // The C# console application reads an input folder (or a path supplied via command line), creates an output folder if needed, enumerates every .xlsx file in the source directory, loads each workbook with Aspose.Cells, applies PdfSaveOptions (including OnePagePerSheet and PDF/A‑1b compliance), and saves each workbook as a PDF in the output folder while logging success or error messages for each file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories.
            // If arguments are not supplied, use default folders relative to the executable.
            string inputFolder = args.Length > 0 ? args[0] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Input");
            string outputFolder = args.Length > 1 ? args[1] : Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "Output");

            Console.WriteLine($"Input folder:  {inputFolder}");
            Console.WriteLine($"Output folder: {outputFolder}");

            // Validate input folder.
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists.
            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                    Console.WriteLine($"Created output folder: {outputFolder}");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to create output folder: {ex.Message}");
                    return;
                }
            }

            // Get all .xlsx files (case‑insensitive) in the input folder.
            string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine("No XLSX files found to process.");
                return;
            }

            Console.WriteLine($"Found {xlsxFiles.Length} XLSX file(s). Starting conversion...");

            foreach (string xlsxPath in xlsxFiles)
            {
                string fileName = Path.GetFileNameWithoutExtension(xlsxPath);
                string pdfPath = Path.Combine(outputFolder, fileName + ".pdf");

                try
                {
                    // Load the workbook.
                    Workbook workbook = new Workbook(xlsxPath);

                    // Configure PDF save options (optional – adjust as needed).
                    PdfSaveOptions pdfOptions = new PdfSaveOptions
                    {
                        // Example options:
                        OnePagePerSheet = true,          // each worksheet on a separate page
                        Compliance = PdfCompliance.PdfA1b // PDF/A‑1b compliance (optional)
                    };

                    // Save as PDF.
                    workbook.Save(pdfPath, pdfOptions);

                    Console.WriteLine($"Successfully converted: {fileName}.xlsx -> {fileName}.pdf");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to convert '{xlsxPath}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}
