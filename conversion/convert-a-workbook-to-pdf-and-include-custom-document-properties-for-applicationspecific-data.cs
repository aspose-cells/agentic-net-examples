// Title: Convert an Excel workbook to PDF/A‑1b and embed custom document properties with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add custom document properties and save workbook as PDF/A-1b | How to export Excel custom properties to PDF using PdfSaveOptions in .NET | Aspose.Cells PDF/A conversion with one page per worksheet and metadata | Embedding application-specific metadata into PDF generated from .xlsx with Aspose.Cells | Set PdfSaveOptions.CustomPropertiesExport to Standard in C# example
// Tags: Aspose.Cells PDF/A conversion with custom document properties | PdfSaveOptions CustomPropertiesExport Standard C# | OnePagePerSheet PDF export from Excel workbook | Embedding application metadata into PDF using Aspose.Cells | C# workbook.Save to PDF with custom properties

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithCustomProperties
{
    // The example loads an .xlsx file, adds custom document properties (AppId, GeneratedBy, ExportDate), configures PdfSaveOptions to export those properties, enforce PDF/A‑1b compliance, and generate one PDF page per worksheet, then saves the workbook as a PDF with the metadata embedded.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input workbook and the output PDF.
            string inputWorkbookPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            try
            {
                // Verify that the input file exists.
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.Error.WriteLine($"Input file not found: {inputWorkbookPath}");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Add custom document properties (application‑specific data).
                workbook.CustomDocumentProperties.Add("AppId", "MyApp-2024");
                workbook.CustomDocumentProperties.Add("GeneratedBy", Environment.UserName);
                workbook.CustomDocumentProperties.Add("ExportDate", DateTime.UtcNow);

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Export custom document properties to the PDF (standard export).
                    CustomPropertiesExport = PdfCustomPropertiesExport.Standard,

                    // Create a PDF/A‑1b compliant file.
                    Compliance = PdfCompliance.PdfA1b,

                    // One page per worksheet.
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF using the configured options.
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputWorkbookPath}\" successfully converted to PDF \"{outputPdfPath}\".");
                Console.WriteLine("Custom document properties were embedded in the PDF.");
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
