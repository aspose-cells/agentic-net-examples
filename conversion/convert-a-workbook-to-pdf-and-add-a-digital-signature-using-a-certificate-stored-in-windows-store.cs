// Title: Convert Excel workbook to PDF and digitally sign it with a Windows certificate using Aspose.Cells and Aspose.Pdf (C#)
// Common Searches: c# convert excel file to pdf with Aspose.Cells and sign the pdf using a certificate from the Windows store | how to locate an X509 certificate by thumbprint or subject name in C# for PDF signing | using reflection to load Aspose.Pdf and apply a digital signature to the first page of a PDF | save an Excel workbook as PDF/A‑1b with one page per sheet using Aspose.Cells | command‑line utility to transform Excel to a signed PDF with Aspose libraries
// Tags: Aspose.Cells Excel to PDF conversion C# | PdfSaveOptions PDF/A-1b one page per sheet | X509 certificate lookup Windows CurrentUser store | Aspose.Pdf digital signature via reflection | sign first page of PDF with certificate C# | command line Excel to signed PDF tool

using System;
using System.IO;
using System.Reflection;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithSignature
{
    // The example loads an Excel workbook with Aspose.Cells, saves it as a PDF/A‑1b file (one page per sheet) using PdfSaveOptions, retrieves an X509 certificate from the CurrentUser\My store by thumbprint or subject name, dynamically loads the Aspose.Pdf assembly via reflection, creates a PdfFileSignature object, signs the first page of the PDF with the found certificate, and overwrites the original PDF.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                if (args.Length < 3)
                {
                    Console.WriteLine("Usage: WorkbookToPdfWithSignature <excelPath> <pdfPath> <certThumbprintOrSubject>");
                    return;
                }

                string excelPath = args[0];
                string pdfPath = args[1];
                string certIdentifier = args[2];

                if (!File.Exists(excelPath))
                {
                    Console.WriteLine($"Error: Excel file not found at '{excelPath}'.");
                    return;
                }

                // -----------------------------------------------------------------
                // 1. Load the workbook and convert it to PDF
                // -----------------------------------------------------------------
                Console.WriteLine("Loading workbook...");
                Workbook workbook = new Workbook(excelPath);

                Console.WriteLine("Saving workbook as PDF...");
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = true
                };
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF saved to '{pdfPath}'.");

                // -----------------------------------------------------------------
                // 2. Retrieve the signing certificate from the Windows certificate store
                // -----------------------------------------------------------------
                Console.WriteLine("Opening Windows certificate store...");
                X509Certificate2 signingCert = FindCertificateInStore(certIdentifier);
                if (signingCert == null)
                {
                    Console.WriteLine($"Error: Certificate with identifier '{certIdentifier}' not found in the CurrentUser\\My store.");
                    return;
                }
                Console.WriteLine($"Certificate found: Subject = {signingCert.Subject}");

                // -----------------------------------------------------------------
                // 3. Sign the generated PDF using Aspose.Pdf (loaded via reflection)
                // -----------------------------------------------------------------
                Console.WriteLine("Signing PDF...");
                SignPdf(pdfPath, signingCert);
                Console.WriteLine("PDF signing completed (if Aspose.Pdf is available).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static X509Certificate2 FindCertificateInStore(string identifier)
        {
            using (X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser))
            {
                store.Open(OpenFlags.ReadOnly);

                // Try to find by thumbprint first (case‑insensitive, ignore spaces)
                string normalizedThumbprint = identifier.Replace(" ", string.Empty).ToUpperInvariant();
                var byThumbprint = store.Certificates.Find(X509FindType.FindByThumbprint, normalizedThumbprint, validOnly: false);
                if (byThumbprint.Count > 0)
                    return byThumbprint[0];

                // If not found, try to find by subject name (contains)
                var bySubject = store.Certificates.Find(X509FindType.FindBySubjectName, identifier, validOnly: false);
                if (bySubject.Count > 0)
                    return bySubject[0];

                return null;
            }
        }

        /// <summary>
        /// Applies a digital signature to a PDF file using the supplied X509Certificate2.
        /// The signed PDF overwrites the original file.
        /// This method uses reflection to avoid a hard compile‑time dependency on Aspose.Pdf.
        /// </summary>
        private static void SignPdf(string pdfFilePath, X509Certificate2 certificate)
        {
            try
            {
                // Load Aspose.Pdf assembly at runtime
                Assembly pdfAssembly = Assembly.Load("Aspose.Pdf");
                if (pdfAssembly == null)
                {
                    Console.WriteLine("Aspose.Pdf assembly not found. Skipping PDF signing.");
                    return;
                }

                // Create Document instance: new Document(pdfFilePath)
                Type documentType = pdfAssembly.GetType("Aspose.Pdf.Document");
                object pdfDocument = Activator.CreateInstance(documentType, pdfFilePath);

                // Create PdfFileSignature instance: new PdfFileSignature(pdfDocument)
                Type signerType = pdfAssembly.GetType("Aspose.Pdf.Facades.PdfFileSignature");
                object pdfSigner = Activator.CreateInstance(signerType, pdfDocument);

                // BindPdf(pdfDocument)
                MethodInfo bindMethod = signerType.GetMethod("BindPdf", new[] { documentType });
                bindMethod.Invoke(pdfSigner, new[] { pdfDocument });

                // Sign(pageNumber, reason, certificate, location, contactInfo, appearancePath)
                MethodInfo signMethod = signerType.GetMethod(
                    "Sign",
                    new[]
                    {
                        typeof(int),
                        typeof(string),
                        typeof(X509Certificate2),
                        typeof(string),
                        typeof(string),
                        typeof(string)
                    });

                int pageNumber = 1;
                string reason = "Document approved";
                string location = "Office";
                string contactInfo = Environment.UserName;
                string appearancePath = null; // No appearance image

                signMethod.Invoke(pdfSigner, new object[] { pageNumber, reason, certificate, location, contactInfo, appearancePath });

                // Save the signed PDF (overwrite original)
                MethodInfo saveMethod = documentType.GetMethod("Save", new[] { typeof(string) });
                saveMethod.Invoke(pdfDocument, new object[] { pdfFilePath });
            }
            catch (FileNotFoundException)
            {
                Console.WriteLine("Aspose.Pdf assembly not found. PDF signing is skipped.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during PDF signing: {ex.Message}");
            }
        }
    }
}
