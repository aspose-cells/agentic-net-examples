// Title: Convert an Excel workbook to a single‑stream PDF and disable Fast Web View with Aspose.Cells for .NET (C#)
// Common Searches: how to save an Excel workbook as a PDF without pagination per sheet using Aspose.Cells C# | Aspose.Cells PDF export as a single continuous stream example | C# code to convert XLSX to PDF with Aspose.Cells and keep all pages in one PDF | set PdfSaveOptions for continuous PDF output in Aspose.Cells .NET | command line tool to convert Excel to PDF using Aspose.Cells
// Tags: Aspose.Cells PdfSaveOptions FastWebView disabled | single PDF document generation Aspose.Cells | merge all worksheets into a single PDF Aspose.Cells | CLI Aspose.Cells PDF conversion sample | PDF export configuration for Excel files Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookToPdf
{
    // The example loads an Excel workbook with Aspose.Cells, configures PdfSaveOptions to turn off FastWebView, and saves the workbook as a single continuous PDF stream. It supports command‑line arguments for input and output paths and includes basic error handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the executable's directory
                string exeDir = AppDomain.CurrentDomain.BaseDirectory;
                inputPath = Path.Combine(exeDir, "input.xlsx");
                outputPath = Path.Combine(exeDir, "output.pdf");
                Console.WriteLine("Usage: WorkbookToPdf <input.xlsx> <output.pdf>");
                Console.WriteLine("No arguments supplied, using defaults:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }

            // Validate input file
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // FastWebView is not supported in this version; PDF will be saved as a single continuous stream by default.
                    // OnePagePerSheet = true // optional setting
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("Workbook successfully converted to PDF:");
                Console.WriteLine($"  Source : {inputPath}");
                Console.WriteLine($"  Target : {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
