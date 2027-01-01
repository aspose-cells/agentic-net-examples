using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

class Program
{
    static void Main()
    {
        // Paths for the intermediate files
        const string excelPath = "SampleWorkbook.xlsx";
        const string pdfPath = "ProtectedOutput.pdf";

        // Passwords for PDF protection
        const string userPassword = "user123";
        const string ownerPassword = "owner123";

        try
        {
            // ------------------------------------------------------------
            // 1. Create a simple workbook (or load an existing one)
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";

            // Populate some data
            sheet.Cells["A1"].PutValue("Aspose.Cells PDF Encryption Demo");
            sheet.Cells["A2"].PutValue("This PDF will be password‑protected.");
            sheet.Cells["A3"].PutValue(DateTime.Now.ToString());

            // Save the workbook as a normal Excel file (optional, just for reference)
            workbook.Save(excelPath, SaveFormat.Xlsx);
            Console.WriteLine($"Excel file saved to '{excelPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error creating or saving the Excel workbook: {ex.Message}");
            return;
        }

        try
        {
            // ------------------------------------------------------------
            // 2. Save the workbook as a password‑protected PDF
            // ------------------------------------------------------------
            // Load the workbook (ensuring the file exists)
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Excel file '{excelPath}' not found.");
                return;
            }

            Workbook workbook = new Workbook(excelPath);

            // Configure PDF save options
            PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true
            };

            // Configure PDF security options (permissions are optional)
            PdfSecurityOptions securityOptions = new PdfSecurityOptions
            {
                UserPassword = userPassword,
                OwnerPassword = ownerPassword
                // Permissions property is not available in this version; omitted.
            };

            // Attach the security options to the PDF save options
            pdfSaveOptions.SecurityOptions = securityOptions;

            // Save the PDF
            workbook.Save(pdfPath, pdfSaveOptions);
            Console.WriteLine($"Password‑protected PDF saved to '{pdfPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during Excel → PDF conversion: {ex.Message}");
            return;
        }

        // ------------------------------------------------------------
        // 3. Verify that the protected PDF exists
        // ------------------------------------------------------------
        try
        {
            if (File.Exists(pdfPath))
            {
                Console.WriteLine($"PDF file '{pdfPath}' exists and is ready for further processing.");
            }
            else
            {
                Console.WriteLine($"PDF file '{pdfPath}' was not found.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error checking PDF file existence: {ex.Message}");
        }
    }
}