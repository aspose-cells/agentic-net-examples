using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfDigitalSignatureDemo
{
    class Program
    {
        /// <summary>
        /// Demonstrates how to add a digital signature to a workbook and then save it as a PDF
        /// using PdfSaveOptions. The resulting PDF is generated from a workbook that already
        /// contains a digital signature, ensuring the authenticity of the source document.
        /// </summary>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Prepare input files and output locations.
            // -----------------------------------------------------------------
            string certificatePath = "certificate.pfx";   // Path to your PFX certificate file
            string certificatePassword = "password";      // Password for the PFX file
            string outputPdfPath = "SignedWorkbook.pdf";

            // Verify that the certificate file exists.
            if (!File.Exists(certificatePath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certificatePath}'.");
                return;
            }

            try
            {
                // -----------------------------------------------------------------
                // 2. Load the X509 certificate.
                // -----------------------------------------------------------------
                X509Certificate2 cert = new X509Certificate2(certificatePath, certificatePassword);
                Console.WriteLine("Certificate loaded successfully.");

                // -----------------------------------------------------------------
                // 3. Create a digital signature instance.
                // -----------------------------------------------------------------
                DigitalSignature digitalSignature = new DigitalSignature(
                    cert,
                    "Document signed by Aspose.Cells demo",
                    DateTime.UtcNow);

                // Optional: set a GUID for the signature line (useful when the workbook
                // contains a SignatureLine shape).
                digitalSignature.Id = Guid.NewGuid();

                // -----------------------------------------------------------------
                // 4. Add the signature to a DigitalSignatureCollection.
                // -----------------------------------------------------------------
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);

                // -----------------------------------------------------------------
                // 5. Create a workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";
                sheet.Cells["A1"].PutValue("Aspose.Cells PDF Digital Signature Demo");
                sheet.Cells["A2"].PutValue("Generated on:");
                sheet.Cells["B2"].PutValue(DateTime.Now);

                // -----------------------------------------------------------------
                // 6. Attach the digital signature collection to the workbook.
                // -----------------------------------------------------------------
                workbook.AddDigitalSignature(signatureCollection);
                Console.WriteLine("Digital signature attached to the workbook.");

                // -----------------------------------------------------------------
                // 7. Configure PdfSaveOptions.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example options – adjust as needed.
                    Compliance = PdfCompliance.PdfA1b,   // PDF/A-1b compliance for long‑term preservation
                    OnePagePerSheet = true,             // Each worksheet becomes a separate PDF page
                    // You can also set other options such as ImageQuality, Optimize, etc.
                };

                // -----------------------------------------------------------------
                // 8. Save the workbook as a PDF using the configured options.
                // -----------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF with digital signature at '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the signed PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}