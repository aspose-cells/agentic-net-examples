// Title: Convert a macro‑enabled XLSM workbook to PDF/A‑2a with Aspose.Cells for .NET while keeping all embedded images
// Common Searches: Aspose.Cells C# convert XLSM to PDF/A-2a preserving pictures | How to export a macro-enabled Excel file to PDF/A-2a using Aspose.Cells .NET | Save XLSM workbook as PDF/A-2a with embedded images using Aspose.Cells | C# code to generate PDF/A-2a from XLSM with Aspose.Cells PdfSaveOptions | Aspose.Cells PDF/A-2a compliance for Excel files that contain images
// Tags: XLSM to PDF/A-2a conversion Aspose.Cells | PdfSaveOptions PdfA2a compliance C# | retain embedded pictures during PDF export Aspose.Cells | macro-enabled Excel PDF/A conversion .NET | Aspose.Cells image rendering in PDF/A output

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfAConversion
{
    // Loads a macro‑enabled XLSM workbook with Aspose.Cells, configures PdfSaveOptions.Compliance to PdfA2a for PDF/A‑2a compliance, and saves it as a PDF while retaining all embedded images; macros are ignored during the conversion.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input XLSM file path
            string inputPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                inputPath = args[0];
            }
            else
            {
                // Default sample file name (ensure this file exists in the executable directory)
                inputPath = "sample.xlsm";
            }

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            // Prepare output PDF file path (same folder, same base name, .pdf extension)
            string outputPath = Path.ChangeExtension(inputPath, ".pdf");

            try
            {
                // Load the XLSM workbook (macros are ignored during conversion)
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options for PDF/A‑2a compliance
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set PDF/A‑2a compliance
                    Compliance = PdfCompliance.PdfA2a

                    // Additional options can be set here if needed, e.g. OnePagePerSheet = false
                };

                // Save the workbook as PDF/A‑2a
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Conversion successful. PDF/A‑2a file saved to \"{outputPath}\".");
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
