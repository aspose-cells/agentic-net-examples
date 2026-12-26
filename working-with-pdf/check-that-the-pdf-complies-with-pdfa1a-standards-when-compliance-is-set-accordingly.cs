using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfAComplianceCheck
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input (if any) and output PDF
            string outputPdfPath = "output_PdfA1a.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with some content
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sample";

                // Populate a few cells
                sheet.Cells["A1"].PutValue("Aspose.Cells PDF/A‑1a Compliance Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);
                sheet.Cells["B1"].PutValue(123.45);
                sheet.Cells["B2"].PutValue("Some text");

                // ------------------------------------------------------------
                // 2. Configure PDF save options for PDF/A‑1a compliance
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set the compliance level to PDF/A‑1a
                    Compliance = PdfCompliance.PdfA1a,

                    // For PDF/A the fonts must be embedded; this is the default,
                    // but we set it explicitly for clarity.
                    EmbedStandardWindowsFonts = true,

                    // Ensure document structure is exported (required for PDF/A‑1a)
                    ExportDocumentStructure = true
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as PDF with the above options
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF/A‑1a to \"{outputPdfPath}\".");

                // ------------------------------------------------------------
                // 4. Verify that the generated PDF contains the PDF/A‑1a identifier
                // ------------------------------------------------------------
                bool isPdfA1a = VerifyPdfACompliance(outputPdfPath, "PDF/A-1a");
                Console.WriteLine(isPdfA1a
                    ? "Verification succeeded: PDF is marked as PDF/A‑1a."
                    : "Verification failed: PDF does not contain PDF/A‑1a marker.");

            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Very basic verification that a PDF file contains the expected PDF/A compliance marker.
        /// This method reads the PDF as a binary string and looks for the compliance identifier.
        /// For production‑grade validation use Aspose.Pdf or a dedicated PDF/A validator.
        /// </summary>
        /// <param name="pdfPath">Path to the PDF file.</param>
        /// <param name="complianceMarker">String that should appear in the PDF (e.g., "PDF/A-1a").</param>
        /// <returns>True if the marker is found; otherwise false.</returns>
        private static bool VerifyPdfACompliance(string pdfPath, string complianceMarker)
        {
            if (!File.Exists(pdfPath))
                return false;

            // Read the file as a byte array and convert to a string using ISO‑8859‑1 (PDFs are binary,
            // but the marker is stored as ASCII, which maps directly in this encoding).
            byte[] pdfBytes = File.ReadAllBytes(pdfPath);
            string pdfContent = System.Text.Encoding.GetEncoding("ISO-8859-1").GetString(pdfBytes);

            // The PDF/A identifier is usually stored in the /GTS_PDFXVersion or /PDFXConformance entry.
            // Searching for the plain marker is sufficient for this simple demo.
            return pdfContent.IndexOf(complianceMarker, StringComparison.OrdinalIgnoreCase) >= 0;
        }
    }
}