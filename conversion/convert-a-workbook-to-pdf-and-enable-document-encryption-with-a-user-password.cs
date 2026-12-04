// Title: How to convert an Excel workbook to a password‑protected PDF with user and owner passwords using Aspose.Cells for .NET (C#)
// Common Searches: C# convert Excel file to PDF and set user password with Aspose.Cells | Aspose.Cells PDF encryption example with owner and user passwords in .NET | Apply PDF security permissions when saving a workbook as PDF using Aspose.Cells | Encrypt PDF generated from .xlsx using Aspose.Cells PdfSaveOptions | Set print and modify permissions for PDF output from Excel in C# Aspose.Cells
// Tags: Aspose.Cells PdfSaveOptions encryption | C# workbook to password protected PDF | PdfSecurityOptions user and owner passwords | PDF permission configuration Aspose.Cells | Excel to PDF conversion with security .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfEncryptionDemo
{
    // The sample loads an Excel workbook with Aspose.Cells, configures PdfSaveOptions and PdfSecurityOptions to define user and owner passwords plus specific permissions, and saves the workbook as an encrypted PDF while handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Define file paths and passwords
            string inputFile = "input.xlsx";
            string outputFile = "output.pdf";
            string userPassword = "user123";   // Password required to open the PDF
            string ownerPassword = "owner123"; // Password that grants full permissions

            // Verify that the input workbook exists
            if (!File.Exists(inputFile))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Create PDF save options
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure security options
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    UserPassword = userPassword,
                    OwnerPassword = ownerPassword,
                    // Example permissions – adjust as needed
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    FillFormsPermission = true,
                    FullQualityPrintPermission = true,
                    AssembleDocumentPermission = false,
                    AccessibilityExtractContent = true
                };

                // Assign the security options to the PDF save options
                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as an encrypted PDF
                workbook.Save(outputFile, pdfSaveOptions);

                Console.WriteLine($"Successfully saved encrypted PDF to \"{outputFile}\".");
                Console.WriteLine($"User password: \"{userPassword}\"");
                Console.WriteLine($"Owner password: \"{ownerPassword}\"");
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
