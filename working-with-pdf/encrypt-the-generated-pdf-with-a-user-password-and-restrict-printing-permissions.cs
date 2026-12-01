// Title: Encrypt a PDF generated from an Aspose.Cells workbook with a user password and disable printing in C#
// Common Searches: C# how to add a user password to a PDF exported from Aspose.Cells workbook | Aspose.Cells PDF save options to prevent printing in .NET | set owner and user passwords for PDF output using Aspose.Cells in C# | disable high‑quality printing when converting Excel to PDF with Aspose.Cells | example of PdfSecurityOptions to restrict PDF permissions in Aspose.Cells
// Tags: Aspose.Cells PDF encryption C# | PdfSecurityOptions printing restriction | user password PDF Aspose.Cells | owner password PDF Aspose.Cells | disable PDF printing Aspose.Cells | Aspose.Cells PDF save options security

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfEncryptionDemo
{
    // The sample creates a workbook, populates cells and a formula, then configures PdfSecurityOptions with a user password, an owner password, and disables all printing permissions before saving the workbook as an encrypted PDF using PdfSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string outputPdfPath = "EncryptedOutput.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook and populate it with data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add some sample data
                sheet.Cells["A1"].PutValue("Aspose.Cells PDF Encryption Demo");
                sheet.Cells["A2"].PutValue("Date:");
                sheet.Cells["B2"].PutValue(DateTime.Now);
                sheet.Cells["A3"].PutValue("Value 1");
                sheet.Cells["B3"].PutValue(123.45);
                sheet.Cells["A4"].PutValue("Value 2");
                sheet.Cells["B4"].PutValue(678.90);
                sheet.Cells["A5"].PutValue("Total");
                sheet.Cells["B5"].Formula = "=SUM(B3:B4)";

                // Calculate formulas so that the total is stored in the cell
                workbook.CalculateFormula();

                // ------------------------------------------------------------
                // 2. Configure PDF security options
                // ------------------------------------------------------------
                // Create a PdfSecurityOptions instance
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    // User password required to open the PDF
                    UserPassword = "User@1234",

                    // Owner password gives full access (kept secret)
                    OwnerPassword = "Owner@5678",

                    // Restrict printing – set to false to disallow printing
                    PrintPermission = false,

                    // Optionally, also disable high‑quality printing
                    FullQualityPrintPermission = false,

                    // You can keep other permissions as needed; here we keep them false
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    FillFormsPermission = false,
                    AnnotationsPermission = false,
                    AssembleDocumentPermission = false
                };

                // Create PdfSaveOptions and assign the security options
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    // PDF/A compliance does NOT allow security settings, so we use default compliance
                    // (or set to PdfCompliance.Pdf15 if you need a specific version)
                    SecurityOptions = securityOptions
                };

                // ------------------------------------------------------------
                // 3. Save the workbook as an encrypted PDF
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"PDF successfully created at '{outputPdfPath}'.");
                Console.WriteLine("The PDF is protected with a user password and printing is disabled.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine("An error occurred while creating the encrypted PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
