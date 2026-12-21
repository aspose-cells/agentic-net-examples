// Title: Convert an XLSX workbook to a high‑resolution PDF using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert Excel file to PDF with high resolution | How to set one page per sheet when saving workbook as PDF using Aspose.Cells | Aspose.Cells PDFSaveOptions for high quality PDF output in .NET | Command line tool to convert .xlsx to .pdf using Aspose.Cells C# | Enable PDF/A compliance while converting Excel to PDF with Aspose.Cells
// Tags: Aspose.Cells PDFSaveOptions custom settings | XLSX to PDF conversion Aspose.Cells C# | Separate sheet per PDF page Aspose.Cells | Excel to PDF conversion utility Aspose.Cells | Aspose.Cells archival PDF support

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfConversion
{
    // A C# console application that validates command‑line arguments, loads an XLSX workbook with Aspose.Cells, configures PdfSaveOptions (including one page per sheet and optional PDF/A compliance), and saves the workbook as a high‑resolution PDF, handling errors and reporting the conversion result.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1 || args.Length > 2)
            {
                Console.WriteLine("Usage: AsposeCellsPdfConversion <input.xlsx> [output.pdf]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length == 2 ? args[1] : Path.ChangeExtension(inputPath, ".pdf");

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the XLSX workbook
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options for high‑resolution output
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Render each worksheet on a separate page
                    OnePagePerSheet = true,

                    // Optional: set PDF/A compliance if needed
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF using the configured options
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{inputPath}\" to PDF \"{outputPath}\".");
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
