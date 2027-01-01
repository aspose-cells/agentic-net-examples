using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace PdfEncryptionDemo
{
    class Program
    {
        static int Main(string[] args)
        {
            // Input and output file names (adjust paths as needed)
            const string outputPdfPath = "EncryptedRestricted.pdf";

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook and populate it with some data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Add some sample data
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.25);
                sheet.Cells["A3"].PutValue("Orange");
                sheet.Cells["B3"].PutValue(0.95);
                sheet.Cells["A4"].PutValue("Total");
                sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so the total is stored before saving
                workbook.CalculateFormula();

                // -----------------------------------------------------------------
                // 2. Configure PDF save options with security settings.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Create and configure security options
                PdfSecurityOptions security = new PdfSecurityOptions
                {
                    // User password required to open the PDF
                    UserPassword = "UserPassword123",

                    // Owner password (optional, but recommended for full control)
                    OwnerPassword = "OwnerPassword123",

                    // Restrict printing: set PrintPermission to false.
                    // If you also want to block high‑quality printing, set FullQualityPrintPermission to false.
                    PrintPermission = false,
                    FullQualityPrintPermission = false,

                    // Other permissions can be left as default (true) or adjusted as needed.
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    FillFormsPermission = false,
                    AnnotationsPermission = false,
                    AssembleDocumentPermission = false,
                    AccessibilityExtractContent = false
                };

                // Assign the security options to the PDF save options
                pdfOptions.SecurityOptions = security;

                // Optional: set compliance level (e.g., PDF/A-1b) if required
                // pdfOptions.Compliance = PdfCompliance.PdfA1b;

                // -----------------------------------------------------------------
                // 3. Save the workbook as an encrypted PDF with restricted printing.
                // -----------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPdfPath}'.");
                Console.WriteLine("The file is protected with a user password and printing is disabled.");
                return 0;
            }
            catch (Exception ex)
            {
                // Output detailed error information; do not hide failures.
                Console.Error.WriteLine("An error occurred while creating the encrypted PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1;
            }
        }
    }
}