// Title: Recalculate all formulas in an XLSX workbook and export it as a password‑protected PDF with Aspose.Cells for .NET (C#)
// Common Searches: C# code to recalculate all Excel formulas and generate a password‑protected PDF using Aspose.Cells | how to apply user and owner passwords when saving an XLSX workbook as PDF with Aspose.Cells .NET | example of using PdfSecurityOptions in Aspose.Cells to restrict PDF permissions | command line tool for converting XLSX to encrypted PDF with formula evaluation in C# | Aspose.Cells PDF export with custom security settings and formula calculation
// Tags: formula recalculation Aspose.Cells C# | password‑protected PDF export Aspose.Cells | PdfSecurityOptions configuration Aspose.Cells | XLSX to PDF conversion with security Aspose.Cells | restrict PDF permissions Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

// The sample loads an XLSX file with Aspose.Cells, forces a full formula recalculation, configures PdfSecurityOptions (user/owner passwords and permission flags), and saves the workbook as a password‑protected PDF. It demonstrates command‑line argument handling, file validation, and error reporting in C#.
class Program
{
    static void Main(string[] args)
    {
        // Determine input and output file paths
        string inputPath;
        string outputPath;
        string userPassword = "User@123";
        string ownerPassword = "Owner@123";

        if (args.Length >= 1)
        {
            inputPath = args[0];
        }
        else
        {
            Console.WriteLine("Please provide the path to the source XLSX file as the first argument.");
            return;
        }

        if (args.Length >= 2)
        {
            outputPath = args[1];
        }
        else
        {
            // Default output file in the same directory with .pdf extension
            outputPath = Path.ChangeExtension(inputPath, ".pdf");
        }

        // Validate input file
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Prepare PDF save options with security (password protection)
            PdfSaveOptions pdfSaveOptions = new PdfSaveOptions();

            PdfSecurityOptions securityOptions = new PdfSecurityOptions
            {
                UserPassword = userPassword,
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

            pdfSaveOptions.SecurityOptions = securityOptions;

            // Save the workbook as a password‑protected PDF
            workbook.Save(outputPath, pdfSaveOptions);

            Console.WriteLine($"Successfully saved PDF to \"{outputPath}\" with user password \"{userPassword}\" and owner password \"{ownerPassword}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
        }
    }
}
