using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfPasswordExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file paths
            string inputXlsxPath = "input.xlsx";
            string outputPdfPath = "output_protected.pdf";

            // Passwords for PDF protection
            const string userPassword = "User123!";
            const string ownerPassword = "Owner123!";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputXlsxPath))
                {
                    Console.Error.WriteLine($"Error: Input file \"{inputXlsxPath}\" does not exist.");
                    return;
                }

                // Load the workbook from the XLSX file
                Workbook workbook = new Workbook(inputXlsxPath);

                // Calculate all formulas in the workbook
                // This ensures that any cells containing formulas are evaluated before saving
                workbook.CalculateFormula();

                // Prepare PDF save options with security (password protection)
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure PDF security options
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    // User password is required to open the PDF (limited permissions)
                    UserPassword = userPassword,

                    // Owner password grants full access and can be used to change permissions
                    OwnerPassword = ownerPassword,

                    // Example permissions – adjust as needed
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    AnnotationsPermission = true,
                    FillFormsPermission = true,
                    FullQualityPrintPermission = true,
                    AssembleDocumentPermission = false,
                    AccessibilityExtractContent = true
                };

                // Assign the security options to the PDF save options
                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as a password‑protected PDF
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"Successfully saved password‑protected PDF to \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}