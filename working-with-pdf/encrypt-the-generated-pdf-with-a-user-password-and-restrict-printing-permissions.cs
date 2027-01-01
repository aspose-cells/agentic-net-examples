// Title: How to encrypt a PDF with a user password and disable printing using Aspose.Cells in C# (.NET)
// Common Searches: C# Aspose.Cells encrypt PDF with user password and block print permission | How to set user and owner passwords for PDF output using Aspose.Cells .NET | Disable printing when saving an Excel workbook as PDF with Aspose.Cells | Apply PdfSecurityOptions to restrict printing in PDF generated from Excel in C# | Create a password‑protected PDF from a workbook and prevent high‑quality printing with Aspose.Cells
// Tags: Aspose.Cells PDF password protection | PdfSecurityOptions restrict printing C# | Aspose.Cells set PDF owner password .NET | Encrypt Excel workbook to PDF with Aspose.Cells | Aspose.Cells PDF save options security configuration

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfEncryptionDemo
{
    // The example creates a Workbook, fills it with sample data, calculates formulas, configures PdfSaveOptions with a PdfSecurityOptions object that sets user and owner passwords, disables printing and other permissions, and then saves the workbook as an encrypted PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Define output PDF file name
            const string outputPdfPath = "EncryptedReport.pdf";

            // Define passwords
            const string userPassword = "User@123";
            const string ownerPassword = "Owner@456";

            try
            {
                // 1. Create a new workbook and populate it with sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Sales Report");
                cells["A3"].PutValue("Product");
                cells["B3"].PutValue("Quantity");
                cells["C3"].PutValue("Price");

                cells["A4"].PutValue("Apple");
                cells["B4"].PutValue(120);
                cells["C4"].PutValue(0.5);

                cells["A5"].PutValue("Banana");
                cells["B5"].PutValue(85);
                cells["C5"].PutValue(0.3);

                // Add a total formula
                cells["B6"].Formula = "=SUM(B4:B5)";
                cells["C6"].Formula = "=SUMPRODUCT(B4:B5,C4:C5)";

                // Calculate formulas so that values are stored before saving
                workbook.CalculateFormula();

                // 2. Configure PDF save options
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    // Optional: set compliance, page layout, etc.
                    OnePagePerSheet = true
                };

                // 3. Configure security options
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    // Set the user password required to open the PDF
                    UserPassword = userPassword,

                    // Set the owner password (full access)
                    OwnerPassword = ownerPassword,

                    // Restrict printing by disabling the print permission
                    PrintPermission = false,

                    // Optionally, also disable high‑quality printing
                    FullQualityPrintPermission = false,

                    // You can fine‑tune other permissions as needed
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,
                    FillFormsPermission = false,
                    AnnotationsPermission = false,
                    AssembleDocumentPermission = false
                };

                // Attach the security options to the PDF save options
                pdfSaveOptions.SecurityOptions = securityOptions;

                // 4. Save the workbook as an encrypted PDF
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"PDF successfully created at '{outputPdfPath}'.");
                Console.WriteLine($"User password: {userPassword}");
                Console.WriteLine("Printing has been disabled for users with the user password.");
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
