// Title: Convert an Excel workbook to PDF/A‑1b in C# while validating digital signatures with Aspose.Cells
// Common Searches: C# how to check digital signatures in an Excel file before saving as PDF using Aspose.Cells | Aspose.Cells convert workbook to PDF only if all signatures are valid | Validate Excel digital signatures and export to PDF/A-1b with Aspose.Cells .NET | Verify workbook signatures in C# then generate PDF with one page per sheet | Aspose.Cells PDF save options for PDF/A-1b compliance with signature verification
// Tags: Aspose.Cells signature assessment | Excel to PDF/A-1b conversion Aspose.Cells | PdfSaveOptions OnePagePerSheet C# | C# workbook signature integrity | Aspose.Cells export with signature validation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithSignatureValidation
{
    // The example loads an Excel workbook, retrieves any digital signatures via GetDigitalSignature, validates each signature, aborts the conversion if any signature is invalid, configures PdfSaveOptions for PDF/A‑1b compliance and one page per sheet, and finally saves the workbook as a PDF file.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputWorkbookPath = "input.xlsx";
            const string outputPdfPath = "output.pdf";

            // Verify that the input file exists
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: The workbook \"{inputWorkbookPath}\" does not exist.");
                return;
            }

            try
            {
                // ------------------------------------------------------------
                // 1. Load the workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(inputWorkbookPath);

                // ------------------------------------------------------------
                // 2. Validate digital signatures (if any)
                // ------------------------------------------------------------
                DigitalSignatureCollection signatures = workbook.GetDigitalSignature();

                if (signatures != null)
                {
                    // Count signatures manually because DigitalSignatureCollection does not expose a Count property
                    int signatureCount = 0;
                    foreach (DigitalSignature _ in signatures)
                        signatureCount++;

                    if (signatureCount > 0)
                    {
                        Console.WriteLine($"A digital signature was found ({signatureCount} signature(s)).");

                        bool allValid = true;
                        foreach (DigitalSignature sig in signatures)
                        {
                            if (!sig.IsValid)
                            {
                                allValid = false;
                                Console.WriteLine($"Invalid signature detected. Details: {sig.Comments}");
                                break;
                            }
                        }

                        if (!allValid)
                        {
                            Console.WriteLine("The digital signature is INVALID. Aborting PDF conversion to preserve document integrity.");
                            return;
                        }

                        Console.WriteLine("All digital signatures are VALID. Proceeding with PDF conversion.");
                    }
                    else
                    {
                        Console.WriteLine("No digital signature was found. Proceeding with PDF conversion.");
                    }
                }
                else
                {
                    Console.WriteLine("No digital signature collection retrieved. Proceeding with PDF conversion.");
                }

                // ------------------------------------------------------------
                // 3. Configure PDF save options (optional customization)
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b, // Create a PDF/A‑1b compliant file
                    OnePagePerSheet = true            // One page per worksheet
                };

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF: \"{outputPdfPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
