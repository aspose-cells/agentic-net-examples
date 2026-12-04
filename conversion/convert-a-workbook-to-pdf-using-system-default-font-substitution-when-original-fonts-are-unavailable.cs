// Title: Convert an Excel workbook to PDF using Aspose.Cells for .NET with system default font fallback and font‑substitution warnings
// Common Searches: c# Aspose.Cells convert Excel to PDF using system default font when original font is missing | how to capture font substitution warnings during Excel to PDF conversion with Aspose.Cells | set fallback font in PdfSaveOptions for Aspose.Cells PDF export | Aspose.Cells generate PDF/A‑1b from workbook with custom warning callback in .NET | command line tool to convert .xlsx to .pdf handling missing fonts using Aspose.Cells
// Tags: Aspose.Cells PdfSaveOptions fallback font | Aspose.Cells font substitution warning callback | C# Excel to PDF conversion with fallback font | Aspose.Cells generate PDF/A‑1b from workbook | Aspose.Cells command line Excel to PDF utility

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfConversion
{
    // Custom warning callback to capture font substitution warnings during rendering
    // The example demonstrates a console application that validates input and output paths, loads an Excel workbook, attaches a custom IWarningCallback to log font‑substitution warnings, configures PdfSaveOptions (including a fallback DefaultFont, PDF/A‑1b compliance, and sheet layout settings), and saves the workbook as a PDF while handling errors and reporting conversion status.
    public class RenderingWarningCallback : IWarningCallback
    {
        public void Warning(WarningInfo warningInfo)
        {
            // Identify font substitution warnings using the ExceptionType enum
            if (warningInfo.Type == ExceptionType.FontSubstitution)
            {
                Console.WriteLine($"[Warning] Font substitution: {warningInfo.Description}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfConversion <input_excel_path> <output_pdf_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(outputPath);
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                try
                {
                    Directory.CreateDirectory(outputDir);
                }
                catch (Exception dirEx)
                {
                    Console.WriteLine($"Failed to create output directory: {outputDir}");
                    Console.WriteLine(dirEx.Message);
                    return;
                }
            }

            try
            {
                // Load the workbook from the input file
                Workbook workbook = new Workbook(inputPath);

                // Attach warning callback to capture font substitution events
                workbook.Settings.WarningCallback = new RenderingWarningCallback();

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false,               // Preserve original sheet layout
                    Compliance = PdfCompliance.PdfA1b,     // Optional: generate PDF/A‑1b compliant file
                    DefaultFont = "Arial"                  // Use system default font when original is missing
                };

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine("Workbook successfully converted to PDF:");
                Console.WriteLine($"  Input : {inputPath}");
                Console.WriteLine($"  Output: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
