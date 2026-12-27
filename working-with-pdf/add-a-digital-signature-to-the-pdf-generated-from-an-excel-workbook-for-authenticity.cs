using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Rendering;

namespace ExcelToSignedPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 1. Path to the source Excel file (e.g., "sample.xlsx")
            // 2. Path to the PFX certificate file (e.g., "mycert.pfx")
            // 3. Password for the PFX file
            // 4. Output PDF file path (e.g., "signed_output.pdf")
            if (args.Length != 4)
            {
                Console.WriteLine("Usage: ExcelToSignedPdf <excelPath> <pfxPath> <pfxPassword> <outputPdfPath>");
                return;
            }

            string excelPath = args[0];
            string pfxPath = args[1];
            string pfxPassword = args[2];
            string outputPdfPath = args[3];

            // Validate input files
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                return;
            }

            if (!File.Exists(pfxPath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{pfxPath}'.");
                return;
            }

            // Temporary PDF file that will be created before final output
            string tempPdfPath = Path.Combine(Path.GetDirectoryName(outputPdfPath) ?? "", "temp_unsigned.pdf");

            try
            {
                // -------------------------------------------------
                // Step 1: Load the Excel workbook
                // -------------------------------------------------
                Workbook workbook = new Workbook(excelPath);

                // -------------------------------------------------
                // Step 2: Add a digital signature to the workbook
                // -------------------------------------------------
                X509Certificate2 cert = new X509Certificate2(pfxPath, pfxPassword, X509KeyStorageFlags.Exportable);
                DigitalSignature digitalSignature = new DigitalSignature(cert, "Document approved", DateTime.Now);
                DigitalSignatureCollection signatures = new DigitalSignatureCollection { digitalSignature };
                workbook.AddDigitalSignature(signatures);
                Console.WriteLine("Digital signature added to the workbook.");

                // -------------------------------------------------
                // Step 3: Save the signed workbook as PDF (unsigned PDF)
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = true
                };

                workbook.Save(tempPdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF to temporary file: {tempPdfPath}");

                // -------------------------------------------------
                // Step 4: Move the temporary PDF to the final output path
                // -------------------------------------------------
                File.Copy(tempPdfPath, outputPdfPath, overwrite: true);
                Console.WriteLine($"Signed PDF saved to: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the temporary PDF file
                try
                {
                    if (File.Exists(tempPdfPath))
                    {
                        File.Delete(tempPdfPath);
                    }
                }
                catch
                {
                    // Ignored – if deletion fails, the file will remain for manual cleanup.
                }
            }
        }
    }
}