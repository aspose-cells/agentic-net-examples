// Title: Convert an HTML spreadsheet to a signed PDF using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells convert HTML workbook to PDF with digital signature | How to sign a PDF generated from HTML using a PFX certificate in Aspose.Cells | Load HTML file into Aspose.Cells workbook and save as PDF/A-1b signed document | Apply digital signature to PDF created from HTML spreadsheet with Aspose.Cells | Aspose.Cells SetDigitalSignature after converting HTML to PDF
// Tags: HTML to PDF conversion with Aspose.Cells | apply digital signature using PFX certificate Aspose.Cells | SetDigitalSignature API Aspose.Cells | PdfSaveOptions PDF/A-1b setting Aspose.Cells | load HTML workbook in C# Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Rendering;

// The example loads an HTML file as a Workbook, configures PDF/A-1b compliance via PdfSaveOptions, loads a PFX certificate to create a DigitalSignature, attaches the signature to the workbook with SetDigitalSignature, saves the signed workbook as a PDF, and then enumerates the signatures to verify their details.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 1. Path to the source HTML file that represents a spreadsheet.
        // 2. Path to the output PDF file.
        // 3. Path to the PFX certificate file.
        // 4. Password for the certificate (can be empty string if not protected).

        if (args.Length < 4)
        {
            Console.WriteLine("Usage: Program.exe <inputHtml> <outputPdf> <certificatePfx> <certificatePassword>");
            return;
        }

        string htmlPath = args[0];
        string pdfPath = args[1];
        string certPath = args[2];
        string certPassword = args[3];

        // Validate input files
        if (!File.Exists(htmlPath))
        {
            Console.WriteLine($"Error: HTML file not found at '{htmlPath}'.");
            return;
        }

        if (!File.Exists(certPath))
        {
            Console.WriteLine($"Error: Certificate file not found at '{certPath}'.");
            return;
        }

        try
        {
            // -----------------------------------------------------------------
            // 1. Load the HTML file into a Workbook.
            // -----------------------------------------------------------------
            Console.WriteLine("Loading HTML file into workbook...");
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Html);
            Workbook workbook = new Workbook(htmlPath, loadOptions);

            // -----------------------------------------------------------------
            // 2. Prepare PDF save options (optional customizations can be added).
            // -----------------------------------------------------------------
            Console.WriteLine("Configuring PDF save options...");
            PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
            {
                // Example: set compliance to PDF/A-1b (optional)
                Compliance = PdfCompliance.PdfA1b,
                OnePagePerSheet = true
            };

            // -----------------------------------------------------------------
            // 3. Load the certificate and create a digital signature.
            // -----------------------------------------------------------------
            Console.WriteLine("Loading certificate and creating digital signature...");
            X509Certificate2 certificate;
            try
            {
                // Load certificate (obsolete warning is acceptable; alternative loaders can be used if needed)
                certificate = new X509Certificate2(certPath, certPassword);
            }
            catch (Exception certEx)
            {
                Console.WriteLine("Failed to load certificate:");
                Console.WriteLine(certEx.Message);
                return;
            }

            DigitalSignature digitalSignature = new DigitalSignature(certificate, "Signed by Aspose.Cells", DateTime.UtcNow);
            DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
            signatureCollection.Add(digitalSignature);

            // -----------------------------------------------------------------
            // 4. Attach the digital signature to the workbook.
            // -----------------------------------------------------------------
            Console.WriteLine("Attaching digital signature to workbook...");
            workbook.SetDigitalSignature(signatureCollection);

            // -----------------------------------------------------------------
            // 5. Save the signed workbook as PDF.
            // -----------------------------------------------------------------
            Console.WriteLine($"Saving signed PDF to '{pdfPath}'...");
            workbook.Save(pdfPath, pdfSaveOptions);

            // -----------------------------------------------------------------
            // 6. Verify that the signature was attached.
            // -----------------------------------------------------------------
            Console.WriteLine("Verifying signature after save...");
            DigitalSignatureCollection retrievedSignatures = workbook.GetDigitalSignature();

            if (retrievedSignatures != null)
            {
                foreach (DigitalSignature sig in retrievedSignatures)
                {
                    Console.WriteLine($"Signature Subject: {sig.Certificate?.Subject ?? "N/A"}");
                    Console.WriteLine($"Comments: {sig.Comments}");
                    Console.WriteLine($"Sign Time (UTC): {sig.SignTime:u}");
                    Console.WriteLine($"Is Valid: {sig.IsValid}");
                }
            }
            else
            {
                Console.WriteLine("No digital signatures were found in the workbook.");
            }

            Console.WriteLine("Process completed successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
