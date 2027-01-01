using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace EmbedFontsInPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input Excel workbook and the output PDF file.
            // Adjust these paths as needed for your environment.
            string inputWorkbookPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            try
            {
                // Verify that the input workbook exists to avoid FileNotFoundException.
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.WriteLine($"Input file not found: {inputWorkbookPath}");
                    return;
                }

                // Load the workbook from the specified file.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // List all fonts that are currently used in the workbook (optional).
                Font[] usedFonts = workbook.GetFonts();
                Console.WriteLine($"Number of distinct fonts in workbook: {usedFonts.Length}");
                foreach (Font font in usedFonts)
                {
                    Console.WriteLine($"- {font.Name}, Size={font.Size}, Bold={font.IsBold}");
                }

                // Configure PDF save options to embed standard Windows fonts.
                // Non‑standard fonts are embedded automatically by Aspose.Cells.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    EmbedStandardWindowsFonts = true
                    // Optional: set PDF/A compliance if you need an archival format.
                    // Compliance = PdfCompliance.PdfA1b,
                    // Optional: one page per worksheet (change as required).
                    // OnePagePerSheet = true
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as a PDF using the configured options.
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}' with fonts embedded.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while embedding fonts and saving the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}