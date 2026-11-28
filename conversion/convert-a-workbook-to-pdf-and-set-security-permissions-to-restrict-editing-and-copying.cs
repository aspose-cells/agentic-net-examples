// Title: Convert an Excel workbook to a secured PDF that disables editing and copying with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert Excel to PDF with edit and copy restrictions | How to apply PDF security permissions when saving a workbook using Aspose.Cells | Set owner and user passwords and disable modify/extract in PDF generated from .xlsx | C# code sample for protecting PDF output from Aspose.Cells workbook conversion | Aspose.Cells PdfSaveOptions security options example for preventing content extraction
// Tags: Aspose.Cells PdfSaveOptions security settings | PDF permission restrictions using PdfSecurityOptions | disable modify document permission in Aspose.Cells PDF export | prevent content extraction from Excel to PDF conversion | owner and user password configuration for PDF in Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace WorkbookToPdfWithSecurity
{
    // The example loads an Excel workbook, creates a PdfSaveOptions object with a PdfSecurityOptions configuration that sets owner and user passwords and disables editing, modifying, and content extraction permissions, then saves the workbook as a protected PDF.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath;
            string outputPath;

            if (args.Length >= 2)
            {
                inputPath = args[0];
                outputPath = args[1];
            }
            else
            {
                // Default file names in the current directory
                inputPath = "input.xlsx";
                outputPath = "output.pdf";
                Console.WriteLine("Usage: WorkbookToPdfWithSecurity <input.xlsx> <output.pdf>");
                Console.WriteLine($"No arguments supplied, using defaults: input='{inputPath}', output='{outputPath}'");
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure security options
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    // Owner password can change any permission
                    OwnerPassword = "OwnerPassword123",

                    // User password is required to open the PDF
                    UserPassword = "UserPassword123",

                    // Allow printing (optional, can be set to false if you also want to restrict printing)
                    PrintPermission = true,

                    // Disallow modifying the document (editing)
                    ModifyDocumentPermission = false,

                    // Disallow extracting content (copying)
                    ExtractContentPermission = false,

                    // Disallow adding or modifying annotations (optional)
                    AnnotationsPermission = false,

                    // Disallow assembling the document (optional)
                    AssembleDocumentPermission = false,

                    // Disallow filling form fields (optional)
                    FillFormsPermission = false,

                    // Disallow full‑quality printing (optional)
                    FullQualityPrintPermission = false
                };

                // Assign the security options to the PDF save options
                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as a secured PDF
                workbook.Save(outputPath, pdfSaveOptions);

                Console.WriteLine($"Workbook '{inputPath}' successfully converted to PDF with security restrictions.");
                Console.WriteLine($"Output file: {outputPath}");
                Console.WriteLine("Security settings applied:");
                Console.WriteLine($"  OwnerPassword: {securityOptions.OwnerPassword}");
                Console.WriteLine($"  UserPassword: {securityOptions.UserPassword}");
                Console.WriteLine($"  PrintPermission: {securityOptions.PrintPermission}");
                Console.WriteLine($"  ModifyDocumentPermission (editing): {securityOptions.ModifyDocumentPermission}");
                Console.WriteLine($"  ExtractContentPermission (copying): {securityOptions.ExtractContentPermission}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}
