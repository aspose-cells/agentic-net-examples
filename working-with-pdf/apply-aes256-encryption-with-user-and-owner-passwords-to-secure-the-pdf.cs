using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfEncryptionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string inputExcelPath = "input.xlsx";
            string outputPdfPath = "output_encrypted.pdf";

            // User‑defined passwords
            const string userPassword = "UserSecret123!";
            const string ownerPassword = "OwnerSecret456!";

            try
            {
                // Verify that the source Excel file exists
                if (!System.IO.File.Exists(inputExcelPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputExcelPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // -----------------------------------------------------------------
                // Configure PDF security (AES‑256 encryption, user & owner passwords)
                // -----------------------------------------------------------------
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    // Set passwords
                    UserPassword = userPassword,
                    OwnerPassword = ownerPassword,

                    // Permissions – adjust as required
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    FillFormsPermission = true,
                    AnnotationsPermission = true,
                    AssembleDocumentPermission = false,
                    FullQualityPrintPermission = true,
                    AccessibilityExtractContent = true
                };

                // If the library version exposes an EncryptionAlgorithm property,
                // set it explicitly to AES‑256. The property is optional – if it does
                // not exist the default encryption (AES‑256) will be used.
                // Uncomment the following line if the property is available:
                // securityOptions.EncryptionAlgorithm = EncryptionAlgorithm.Aes256;

                // Configure PDF save options and attach the security settings
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    SecurityOptions = securityOptions,

                    // Optional: set compliance, page layout, etc.
                    // Compliance = PdfCompliance.PdfA1b,
                    // OnePagePerSheet = true
                };

                // Save the workbook as an encrypted PDF
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"PDF successfully created and encrypted at \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine("An error occurred while creating the encrypted PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}