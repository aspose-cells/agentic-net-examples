using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfEncryptionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Change as needed.
            const string sourceExcelPath = "input.xlsx";
            // Path for the encrypted PDF output.
            const string outputPdfPath = "encrypted_output.pdf";

            // Passwords for PDF protection.
            const string userPassword = "UserPassword123!";
            const string ownerPassword = "OwnerPassword456!";

            try
            {
                // Load the workbook (create a new one if the source file does not exist).
                Workbook workbook;
                if (File.Exists(sourceExcelPath))
                {
                    workbook = new Workbook(sourceExcelPath);
                }
                else
                {
                    // Create a simple workbook with some data for demonstration.
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Demo";
                    ws.Cells["A1"].PutValue("Aspose.Cells PDF Encryption Demo");
                    ws.Cells["A2"].PutValue(DateTime.Now);
                }

                // Prepare PDF save options.
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure security options.
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    // Set both user and owner passwords.
                    UserPassword = userPassword,
                    OwnerPassword = ownerPassword,

                    // Permissions – adjust as required.
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    AnnotationsPermission = true,
                    FillFormsPermission = true,
                    AccessibilityExtractContent = true,
                    AssembleDocumentPermission = false,
                    FullQualityPrintPermission = true
                };

                // Attach the security options to the PDF save options.
                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as an encrypted PDF.
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}' with AES‑256 encryption.");
                Console.WriteLine($"User password: {userPassword}");
                Console.WriteLine($"Owner password: {ownerPassword}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the encrypted PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}