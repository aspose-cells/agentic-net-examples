// Title: Convert an Excel workbook to a password‑protected PDF with Aspose.Cells for .NET
// Common Searches: C# code to save an .xlsx file as an encrypted PDF using Aspose.Cells | how to apply user and owner passwords when exporting Excel to PDF with Aspose.Cells | Aspose.Cells PdfSaveOptions set security permissions example in C# | encrypt PDF generated from workbook with specific permissions Aspose.Cells .NET | convert Excel to PDF and require password to open using Aspose.Cells library
// Tags: Aspose.Cells PdfSecurityOptions configuration | Excel workbook to password protected PDF .NET | PdfSaveOptions with user and owner passwords | PDF permission settings using Aspose.Cells | Encrypt PDF output from Aspose.Cells conversion

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace WorkbookToPdfWithEncryption
{
    // Loads an Excel workbook, configures PdfSaveOptions with PdfSecurityOptions (user and owner passwords plus granular permissions), and saves the workbook as an encrypted PDF, handling conversion and encryption errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths.
            // If arguments are supplied, use them; otherwise fall back to default names in the executable directory.
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output_encrypted.pdf";

            // Define the user password that will be required to open the PDF.
            const string userPassword = "UserPassword123";

            // (Optional) Define an owner password that grants full permissions when supplied.
            const string ownerPassword = "OwnerPassword456";

            try
            {
                // Load the workbook. This will throw if the file does not exist or is not a valid Excel file.
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");

                // Prepare PDF save options.
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure security options.
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    UserPassword = userPassword,
                    OwnerPassword = ownerPassword,
                    // Example permissions – adjust as needed.
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    FillFormsPermission = true,
                    FullQualityPrintPermission = true,
                    AssembleDocumentPermission = false,
                    AccessibilityExtractContent = true,
                    ExtractContentPermission = false,
                    AnnotationsPermission = true
                };

                // Attach the security options to the PDF save options.
                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as a PDF with the specified security settings.
                workbook.Save(outputPath, pdfSaveOptions);
                Console.WriteLine($"Workbook successfully saved as encrypted PDF to \"{outputPath}\".");
                Console.WriteLine($"User password required to open the PDF: \"{userPassword}\"");
            }
            catch (Exception ex)
            {
                // Output detailed error information.
                Console.Error.WriteLine("An error occurred during conversion or encryption:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
