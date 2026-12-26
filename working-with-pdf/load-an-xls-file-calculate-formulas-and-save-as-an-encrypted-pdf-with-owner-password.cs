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
            // Define file paths and passwords
            string inputFilePath = "input.xls";
            string outputFilePath = "output.pdf";
            string ownerPassword = "owner123";

            // Verify that the input file exists
            if (!File.Exists(inputFilePath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputFilePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the XLS workbook
                Workbook workbook = new Workbook(inputFilePath);
                Console.WriteLine($"Loaded workbook from \"{inputFilePath}\".");

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();
                Console.WriteLine("All formulas have been calculated.");

                // Prepare PDF save options
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure PDF security options (owner password only)
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    OwnerPassword = ownerPassword,
                    // Optional: set a user password if you want to require it for opening
                    // UserPassword = "user123",
                    // Example permissions (adjust as needed)
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    AnnotationsPermission = true,
                    FillFormsPermission = true,
                    AssembleDocumentPermission = false,
                    FullQualityPrintPermission = true,
                    AccessibilityExtractContent = true
                };

                // Assign security options to PDF save options
                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as an encrypted PDF
                workbook.Save(outputFilePath, pdfSaveOptions);
                Console.WriteLine($"Workbook successfully saved as encrypted PDF to \"{outputFilePath}\".");
                Console.WriteLine($"Owner password set to \"{ownerPassword}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}