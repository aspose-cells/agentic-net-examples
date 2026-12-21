// Title: Configure PdfSaveOptions for PDF/A‑1b compliance, image resampling, and security when converting Excel to PDF with Aspose.Cells in C#
// Common Searches: Aspose.Cells C# set PDF/A-1b compliance with PdfSaveOptions | How to add password protection and permissions to PDF export using Aspose.Cells | Configure one page per worksheet and embed Windows fonts in Aspose.Cells PDF conversion | Resample images to 96 DPI and set JPEG quality when saving workbook as PDF with Aspose.Cells | Export custom document properties to PDF info dictionary using Aspose.Cells
// Tags: PdfSaveOptions PDF/A-1b mode Aspose.Cells | PdfSecurityOptions owner and user passwords Aspose.Cells | embed standard Windows fonts PDF Aspose.Cells | one page per sheet PDF export Aspose.Cells | image resample 96 DPI JPEG quality Aspose.Cells | custom properties export PDF info Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfExportDemo
{
    // The example loads an Excel workbook, creates a PdfSaveOptions object that enables PDF/A‑1b compliance, forces one page per worksheet, embeds standard Windows fonts, exports custom document properties, and resamples images to 96 DPI with 80 % JPEG quality. It also applies PdfSecurityOptions with owner and user passwords and specific permissions before saving the workbook as a PDF.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise fall back to default names in the executable directory.
            string exeDirectory = AppDomain.CurrentDomain.BaseDirectory;
            string inputPath = args.Length > 0 ? args[0] : Path.Combine(exeDirectory, "input.xlsx");
            string outputPath = args.Length > 1 ? args[1] : Path.Combine(exeDirectory, "output.pdf");

            // Validate the input workbook file.
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input workbook not found at '{inputPath}'.");
                return;
            }

            // Ensure the output directory exists.
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.Error.WriteLine("Failed to create output directory:");
                Console.Error.WriteLine(dirEx.ToString());
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // -----------------------------------------------------------------
                // Create and configure PdfSaveOptions.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Export as PDF/A-1b (archival compliance).
                    Compliance = PdfCompliance.PdfA1b,

                    // Export each worksheet on a separate page.
                    OnePagePerSheet = true,

                    // Include custom document properties in the PDF info dictionary.
                    CustomPropertiesExport = PdfCustomPropertiesExport.Standard,

                    // Enable embedding of standard Windows fonts (helps with PDF/A compliance).
                    EmbedStandardWindowsFonts = true,

                    // Export the document structure for better accessibility.
                    ExportDocumentStructure = true
                };

                // Resample images to 96 PPI and set JPEG quality to 80 (optional).
                pdfOptions.SetImageResample(96, 80);

                // -----------------------------------------------------------------
                // Optional: Configure PDF security (password protection and permissions).
                // -----------------------------------------------------------------
                PdfSecurityOptions security = new PdfSecurityOptions
                {
                    OwnerPassword = "ownerPassword123",
                    UserPassword = "userPassword123",
                    AccessibilityExtractContent = true,
                    ExtractContentPermission = false,
                    PrintPermission = true,
                    ModifyDocumentPermission = false
                };
                pdfOptions.SecurityOptions = security;

                // -----------------------------------------------------------------
                // Save the workbook as PDF using the configured options.
                // -----------------------------------------------------------------
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output full exception details to aid debugging.
                Console.Error.WriteLine("An error occurred during PDF conversion:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
