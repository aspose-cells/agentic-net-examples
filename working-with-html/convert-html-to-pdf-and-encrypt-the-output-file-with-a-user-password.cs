// Title: Convert an HTML file to a password‑protected PDF using Aspose.Cells for .NET (C#)
// Common Searches: c# convert html file to pdf with user password using Aspose.Cells | how to set PDF security options when saving a workbook as PDF in Aspose.Cells | Aspose.Cells encrypt PDF output generated from an HTML workbook | configure print and edit permissions for PDF created from HTML with Aspose.Cells | load html into a workbook and save as protected pdf programmatically in .NET
// Tags: html to pdf conversion aspose.cells | pdfsecurityoptions user password aspose.cells | pdfsaveoptions encryption aspose.cells | loadoptions loadformat.html aspose.cells | pdf permission configuration aspose.cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

// The program loads an HTML file into an Aspose.Cells Workbook using LoadOptions, sets up PdfSecurityOptions (user and owner passwords plus permission flags) through PdfSaveOptions, and saves the workbook as an encrypted PDF file.
class Program
{
    static void Main(string[] args)
    {
        // Expect three arguments: input HTML file, output PDF file, user password
        if (args.Length != 3)
        {
            Console.WriteLine("Usage: Program <input.html> <output.pdf> <userPassword>");
            return;
        }

        string inputHtmlPath = args[0];
        string outputPdfPath = args[1];
        string userPassword = args[2];

        // Verify that the input file exists
        if (!System.IO.File.Exists(inputHtmlPath))
        {
            Console.WriteLine($"Error: Input file \"{inputHtmlPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the HTML file into a workbook.
            // Use LoadOptions with LoadFormat.Html to ensure proper parsing.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
            Workbook workbook = new Workbook(inputHtmlPath, loadOptions);

            // Prepare PDF save options.
            PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

            // Configure PDF security options.
            PdfSecurityOptions securityOptions = new PdfSecurityOptions
            {
                // Set the user password that will be required to open the PDF.
                UserPassword = userPassword,

                // Owner password can be set to the same value or a different one.
                // Here we use the same password for simplicity.
                OwnerPassword = userPassword,

                // Example permissions – adjust as needed.
                PrintPermission = true,
                ModifyDocumentPermission = false,
                ExtractContentPermission = false,
                AnnotationsPermission = true,
                FillFormsPermission = true,
                FullQualityPrintPermission = true,
                AssembleDocumentPermission = false,
                AccessibilityExtractContent = true
            };

            // Attach the security options to the PDF save options.
            pdfSaveOptions.SecurityOptions = securityOptions;

            // Save the workbook as a PDF with the defined security settings.
            workbook.Save(outputPdfPath, pdfSaveOptions);

            Console.WriteLine($"HTML file \"{inputHtmlPath}\" successfully converted to encrypted PDF \"{outputPdfPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during conversion:");
            Console.WriteLine(ex.Message);
        }
    }
}
