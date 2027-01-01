using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfEncryptionDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file (replace with your actual file path)
            const string inputExcelPath = "input.xlsx";
            // Output encrypted PDF file
            const string outputPdfPath = "encrypted_output.pdf";

            // User password for opening the PDF
            const string userPassword = "MySecretUserPassword";

            try
            {
                // Verify that the input Excel file exists
                if (!File.Exists(inputExcelPath))
                {
                    Console.WriteLine($"Error: Input file \"{inputExcelPath}\" does not exist.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                // Create PDF save options
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure PDF security options (user password only)
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    UserPassword = userPassword
                };

                // Assign the security options to the PDF save options
                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as an encrypted PDF
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine("PDF successfully saved and encrypted with a user password.");
                Console.WriteLine($"Output file: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook or saving the PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}