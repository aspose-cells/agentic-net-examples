// Title: Create an Excel workbook and save it as PDF/A‑1a using Aspose.Cells in C#
// Common Searches: how to save an Excel file as PDF/A-1a with Aspose.Cells in C# | Aspose.Cells C# set PdfSaveOptions compliance to PDF/A-1a | C# generate PDF/A-1a from workbook and embed fonts using Aspose | verify PDF/A-1a compliance when exporting Excel to PDF with Aspose.Cells | sample code for PDF/A-1a export using Aspose.Cells PdfSaveOptions
// Tags: Aspose.Cells PdfSaveOptions compliance PDF/A-1a | C# export Excel to PDF/A-1a | embed fonts in PDF/A-1a Aspose.Cells | generate PDF/A-1a from workbook C# | validate PDF/A-1a compliance Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfAComplianceCheck
{
    // The example creates a simple workbook, populates cells, configures PdfSaveOptions with Compliance set to PdfA1a and font embedding enabled, then saves the workbook as a PDF/A‑1a file, demonstrating how to produce standards‑compliant PDFs from Excel using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            const string workbookPath = "SampleWorkbook.xlsx";
            const string pdfPath = "SamplePdfA1a.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a simple workbook that will be saved as PDF/A‑1a
                // ------------------------------------------------------------
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = "Report";

                // Populate some data
                ws.Cells["A1"].PutValue("Product");
                ws.Cells["B1"].PutValue("Quantity");
                ws.Cells["A2"].PutValue("Apples");
                ws.Cells["B2"].PutValue(120);
                ws.Cells["A3"].PutValue("Oranges");
                ws.Cells["B3"].PutValue(85);

                // Save the workbook as an intermediate XLSX (optional)
                wb.Save(workbookPath, SaveFormat.Xlsx);

                // ------------------------------------------------------------
                // 2. Configure PDF save options for PDF/A‑1a compliance
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set the compliance level to PDF/A‑1a
                    Compliance = PdfCompliance.PdfA1a,
                    // Ensure fonts are embedded (true by default)
                    EmbedStandardWindowsFonts = true
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as PDF/A‑1a
                // ------------------------------------------------------------
                wb.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF/A‑1a to '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors (e.g., missing license, I/O issues)
                Console.WriteLine("An error occurred while processing the PDF/A‑1a check:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Optional clean‑up of temporary files
                // if (File.Exists(workbookPath)) File.Delete(workbookPath);
                // if (File.Exists(pdfPath)) File.Delete(pdfPath);
            }
        }
    }
}
