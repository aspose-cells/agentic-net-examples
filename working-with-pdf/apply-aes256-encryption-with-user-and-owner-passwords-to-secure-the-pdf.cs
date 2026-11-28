// Title: Encrypt an Excel workbook to a password‑protected PDF using AES‑256 with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells encrypt Excel to PDF with AES‑256 and set owner password | How to apply PDF security options in Aspose.Cells for .NET | Save workbook as password protected PDF using Aspose.Cells PdfSecurityOptions | Aspose.Cells PDF encryption example with user and owner passwords in C# | Generate AES‑256 encrypted PDF from Excel using Aspose.Cells API
// Tags: Aspose.Cells AES-256 PDF encryption | PdfSecurityOptions password protection | C# save workbook as encrypted PDF | Excel to PDF security settings | owner password PDF Aspose.Cells | user password PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfEncryptionDemo
{
    // The sample loads an Excel file with Aspose.Cells, configures PdfSecurityOptions to enable AES‑256 encryption, sets user and owner passwords along with specific permissions, attaches the security options to PdfSaveOptions, and saves the workbook as a password‑protected PDF.
    class Program
    {
        static int Main(string[] args)
        {
            // ------------------------------------------------------------
            // Expected arguments:
            //   args[0] - path to the source Excel file (e.g., "input.xlsx")
            //   args[1] - path for the encrypted PDF output (e.g., "output.pdf")
            // ------------------------------------------------------------
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Fallback to default file names in the current directory
                inputPath = "input.xlsx";
                outputPath = "secured_output.pdf";
                Console.WriteLine("Usage: AsposeCellsPdfEncryptionDemo <input.xlsx> <output.pdf>");
                Console.WriteLine($"No arguments supplied – using defaults:\n  Input : {inputPath}\n  Output: {outputPath}");
            }

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return 1;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // --------------------------------------------------------
                // Configure PDF security (AES‑256 encryption is the default)
                // --------------------------------------------------------
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    OwnerPassword = "OwnerPassword123!",
                    UserPassword = "UserPassword123!",
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    AnnotationsPermission = true,
                    FillFormsPermission = true,
                    AssembleDocumentPermission = false,
                    FullQualityPrintPermission = true,
                    AccessibilityExtractContent = true
                };

                // Create PDF save options and attach the security settings
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    SecurityOptions = securityOptions
                };

                // Save the workbook as an encrypted PDF
                workbook.Save(outputPath, pdfSaveOptions);

                Console.WriteLine($"PDF successfully created and encrypted at \"{outputPath}\".");
                Console.WriteLine("Owner Password: OwnerPassword123!");
                Console.WriteLine("User Password : UserPassword123!");
                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 1;
            }
        }
    }
}
