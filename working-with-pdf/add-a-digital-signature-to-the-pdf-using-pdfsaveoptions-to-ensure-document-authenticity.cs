// Title: Digitally sign a PDF created from an Excel workbook using Aspose.Cells PdfSaveOptions in C#
// Common Searches: C# code to add an X509 digital signature to a PDF saved from an Excel file with Aspose.Cells | Aspose.Cells PdfSaveOptions example for PDF/A-1b compliance with a digital signature | How to embed a PFX certificate into a PDF generated from a workbook in .NET | SetDigitalSignature on a workbook before saving as PDF using Aspose.Cells | Create a signed PDF/A-1b from Excel using Aspose.Cells and X509Certificate2
// Tags: Aspose.Cells SetDigitalSignature method | PdfSaveOptions PDF/A-1b output | X509Certificate2 digital signature for PDF | signed PDF generation from Excel C# | embed PFX certificate in PDF with Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsPdfDigitalSignatureDemo
{
    // The sample loads or creates an Excel workbook, reads an X509 certificate from a PFX file, builds a DigitalSignature object, attaches it to the workbook via SetDigitalSignature, configures PdfSaveOptions with PDF/A-1b compliance and one page per sheet, and saves the workbook as a PDF, producing a PDF that contains the embedded digital signature.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these paths to point to real files on your machine.
            string sourceWorkbookPath = "input.xlsx";          // Existing Excel file (can be empty – will be created if missing)
            string certificatePath   = "certificate.pfx";     // PFX file containing the signing certificate
            string certificatePassword = "password";           // Password for the PFX file
            string outputPdfPath     = "signed_output.pdf";   // Resulting signed PDF

            try
            {
                // ------------------------------------------------------------
                // 1. Load or create the workbook that will be converted to PDF
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(sourceWorkbookPath))
                {
                    workbook = new Workbook(sourceWorkbookPath);
                }
                else
                {
                    // Create a simple workbook if the source does not exist
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "Demo";
                    ws.Cells["A1"].PutValue("Aspose.Cells PDF Digital Signature Demo");
                    ws.Cells["A2"].PutValue(DateTime.Now);
                }

                // ------------------------------------------------------------
                // 2. Load the signing certificate (X509) from the PFX file
                // ------------------------------------------------------------
                if (!File.Exists(certificatePath))
                {
                    Console.WriteLine($"Certificate file not found: {certificatePath}");
                    return;
                }

                X509Certificate2 signingCertificate = new X509Certificate2(certificatePath, certificatePassword);
                if (!signingCertificate.HasPrivateKey)
                {
                    Console.WriteLine("The provided certificate does not contain a private key required for signing.");
                    return;
                }

                // ------------------------------------------------------------
                // 3. Create a DigitalSignature object using the certificate
                // ------------------------------------------------------------
                DigitalSignature digitalSignature = new DigitalSignature(
                    signingCertificate,
                    "Document signed by Aspose.Cells demo",
                    DateTime.UtcNow);

                // Optional: set a GUID to link the signature with a signature line (if any)
                digitalSignature.Id = Guid.NewGuid();

                // ------------------------------------------------------------
                // 4. Attach the digital signature to the workbook
                // ------------------------------------------------------------
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);
                workbook.SetDigitalSignature(signatureCollection);

                // ------------------------------------------------------------
                // 5. Prepare PdfSaveOptions – this is where we control PDF output
                // ------------------------------------------------------------
                PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                {
                    // Use PDF/A-1b compliance – this embeds the signature information
                    // and makes the PDF suitable for long‑term archiving.
                    Compliance = PdfCompliance.PdfA1b,

                    // One page per worksheet makes verification easier.
                    OnePagePerSheet = true
                };

                // ------------------------------------------------------------
                // 6. Save the workbook as a PDF. The digital signature that was
                //    attached to the workbook is carried over into the PDF.
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfSaveOptions);

                Console.WriteLine($"PDF successfully saved and digitally signed: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the signed PDF:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
