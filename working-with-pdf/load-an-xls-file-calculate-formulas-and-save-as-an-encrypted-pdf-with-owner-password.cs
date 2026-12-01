// Title: Recalculate formulas in an XLS workbook and save it as an owner‑password‑protected PDF using Aspose.Cells for .NET
// Common Searches: C# recalculate all formulas in an Excel file before exporting to PDF with Aspose.Cells | How to create an encrypted PDF with only an owner password using Aspose.Cells .NET | Set specific PDF permissions (print, fill forms) when converting XLS to PDF in C# | Aspose.Cells example for saving a workbook as a password‑protected PDF without a user password
// Tags: Aspose.Cells calculate formulas before PDF export | owner password PDF encryption Aspose.Cells | PdfSaveOptions security configuration C# | XLS to encrypted PDF conversion Aspose.Cells | PDF permissions setup Aspose.Cells .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfEncryptionDemo
{
    // The sample loads an XLS workbook with Aspose.Cells, recalculates all formulas, configures PdfSaveOptions and PdfSecurityOptions (owner password, no user password, custom permissions), and saves the workbook as an encrypted PDF.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input XLS file and the output encrypted PDF file.
            const string inputXlsPath = "input.xls";
            const string outputPdfPath = "encrypted_output.pdf";

            // Owner password for the encrypted PDF. The user password is left empty,
            // which means the PDF can be opened without a password but cannot be modified
            // without the owner password.
            const string ownerPassword = "OwnerSecret123";

            try
            {
                // Load the XLS workbook.
                Workbook workbook = new Workbook(inputXlsPath);
                Console.WriteLine($"Loaded workbook from '{inputXlsPath}'.");

                // Recalculate all formulas in the workbook.
                workbook.CalculateFormula();
                Console.WriteLine("All formulas have been recalculated.");

                // Prepare PDF save options with security settings.
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure PDF security options.
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    OwnerPassword = ownerPassword,
                    // No user password – the document can be opened without a password.
                    UserPassword = string.Empty,

                    // Example permissions – adjust as needed.
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    AnnotationsPermission = true,
                    FillFormsPermission = true,
                    AssembleDocumentPermission = false,
                    FullQualityPrintPermission = true,
                    AccessibilityExtractContent = true
                };

                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as an encrypted PDF.
                workbook.Save(outputPdfPath, pdfSaveOptions);
                Console.WriteLine($"Workbook saved as encrypted PDF to '{outputPdfPath}'.");
                Console.WriteLine($"Owner password set to: '{ownerPassword}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
