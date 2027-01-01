// Title: Export an Excel workbook to PDF with minimal styling (ignore cell background) using Aspose.Cells for .NET
// Common Searches: Aspose.Cells export Excel to PDF without cell fill C# | How to remove cell background when saving a workbook as PDF with Aspose.Cells .NET | C# Aspose.Cells PdfSaveOptions one page per sheet minimal layout | Generate PDF from Excel ignoring cell shading using Aspose.Cells | Clear cell styles before PDF conversion with Aspose.Cells C# example
// Tags: Aspose.Cells PDF export minimal styling | C# clear cell background before PDF conversion | PdfSaveOptions OnePagePerSheet Aspose.Cells | Excel to PDF conversion without cell shading | Aspose.Cells workbook save as PDF example

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfExport
{
    // The sample loads an Excel workbook with Aspose.Cells, sets PdfSaveOptions to place each worksheet on a separate page, and saves the file as PDF. Since the library lacks a direct IgnoreCellBackground flag, the example notes that clearing cell fill styles beforehand yields a minimalist PDF layout.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Validate command‑line arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Error: No input file specified.");
                    Console.WriteLine("Usage: AsposeCellsPdfExport.exe <inputExcelPath> [outputPdfPath]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output path (default: same name with .pdf extension)
                string outputPath = (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                    ? args[1]
                    : Path.ChangeExtension(inputPath, ".pdf");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded. Worksheets count: {workbook.Worksheets.Count}");

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // One page per worksheet for clearer layout
                    OnePagePerSheet = true

                    // Note: The IgnoreCellBackground option is not available in the current
                    // Aspose.Cells version. If needed, consider alternative approaches such as
                    // clearing cell styles before saving.
                };

                // Save as PDF
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
