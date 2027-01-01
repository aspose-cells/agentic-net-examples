// Title: Convert an Excel workbook to a password‑protected PDF that blocks editing and copying using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert Excel to PDF with user and owner passwords | How to disable editing and content extraction in PDF generated from a workbook using Aspose.Cells | Set PDF security permissions (no modify, no copy) when saving a workbook as PDF in .NET | C# Aspose.Cells PDFSaveOptions security options example | Create a secured PDF from XLSX with printing allowed but editing disabled using Aspose.Cells
// Tags: Aspose.Cells PDFSaveOptions security settings | C# workbook to protected PDF conversion | disable PDF editing with Aspose.Cells | restrict PDF copying using PdfSecurityOptions | owner password and user password PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfSecurityDemo
{
    // The example loads an existing Excel file (or creates a sample workbook), configures PdfSaveOptions with PdfSecurityOptions—including owner and user passwords, printing allowed, and editing, copying, annotation, form‑filling, and document assembly disabled—and saves the workbook as a PDF that enforces these security restrictions.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output PDF
            string inputPath = "input.xlsx";
            string outputPath = "output.pdf";

            try
            {
                Workbook workbook;

                // Load existing workbook if it exists; otherwise create a simple one
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "SampleData";

                    // Populate some sample data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Price");
                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(1.20);
                    sheet.Cells["A3"].PutValue("Orange");
                    sheet.Cells["B3"].PutValue(0.80);
                    sheet.Cells["A4"].PutValue("Total");
                    sheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                    // Calculate formulas so the total is stored
                    workbook.CalculateFormula();
                }

                // Configure PDF save options
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

                // Configure security options to restrict editing and copying
                PdfSecurityOptions securityOptions = new PdfSecurityOptions
                {
                    // Owner password can change permissions; user password is required to open the PDF
                    OwnerPassword = "Owner@123",
                    UserPassword = "User@123",

                    // Allow printing but disallow modifications and content extraction (copying)
                    PrintPermission = true,
                    ModifyDocumentPermission = false,
                    ExtractContentPermission = false,

                    // Optional: keep annotation and form filling permissions disabled
                    AnnotationsPermission = false,
                    FillFormsPermission = false,

                    // Optional: disallow assembling pages
                    AssembleDocumentPermission = false
                };

                // Attach security options to the PDF save options
                pdfSaveOptions.SecurityOptions = securityOptions;

                // Save the workbook as a secured PDF
                Console.WriteLine($"Saving PDF to \"{outputPath}\" with security restrictions...");
                workbook.Save(outputPath, pdfSaveOptions);

                Console.WriteLine("PDF file created successfully with the specified security permissions.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the conversion process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
