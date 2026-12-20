// Title: How to add a centered top header to each PDF page when converting an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set center-aligned header for PDF output | Add a top centered header to PDF pages during Excel to PDF conversion with Aspose.Cells | C# PageSetup SetHeader center alignment for PDF generation using Aspose.Cells | Configure PdfSaveOptions to keep header/footer when saving workbook as PDF in Aspose.Cells | How to use &C placeholder in Aspose.Cells header string for PDF export
// Tags: PageSetup SetHeader centered header | Aspose.Cells PDF header export | Excel to PDF conversion with header | PdfSaveOptions PDF/A compliance | C# Aspose.Cells header/footer settings

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfHeaderDemo
{
    // The example loads or creates an Excel workbook, uses PageSetup.SetHeader with the &C placeholder to place a centered header on every worksheet, configures PdfSaveOptions (including PDF/A‑1b compliance), and saves the workbook as a PDF where the header appears centered at the top of each page.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output.pdf";

            // Ensure the Aspose.Cells license is set if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a sample workbook.
            if (File.Exists(inputExcelPath))
            {
                try
                {
                    workbook = new Workbook(inputExcelPath);
                    Console.WriteLine($"Loaded workbook from \"{inputExcelPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                ws.Name = "SampleSheet";

                // Populate some sample data
                ws.Cells["A1"].PutValue("Demo Data");
                ws.Cells["A2"].PutValue(123);
                ws.Cells["B2"].PutValue(456);
                ws.Cells["C2"].PutValue(789);

                // Save the sample workbook for reference (optional)
                try
                {
                    workbook.Save(inputExcelPath);
                    Console.WriteLine($"Created sample workbook and saved as \"{inputExcelPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving sample workbook: {ex.Message}");
                    return;
                }
            }

            // Define the header text you want to appear centered at the top of each PDF page.
            string headerText = "My PDF Report";

            // Apply the header to every worksheet in the workbook.
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // The PageSetup object provides access to header/footer settings.
                PageSetup pageSetup = sheet.PageSetup;

                // Clear any existing header sections (optional, ensures only our text appears).
                pageSetup.SetHeader(0, string.Empty); // Left section
                pageSetup.SetHeader(2, string.Empty); // Right section

                // Set the center section of the header.
                // &C is the placeholder for center alignment in Aspose.Cells header/footer strings.
                pageSetup.SetHeader(1, $"&C{headerText}");
            }

            // Configure PDF save options if you need custom behavior (e.g., compliance, one page per sheet).
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Example options – adjust as needed.
                Compliance = PdfCompliance.PdfA1b,
                OnePagePerSheet = false
                // PrintHeadersFooters is true by default; no need to set explicitly.
            };

            // Save the workbook as PDF using the configured options.
            try
            {
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to \"{outputPdfPath}\" with centered header on each page.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving PDF: {ex.Message}");
            }
        }
    }
}
