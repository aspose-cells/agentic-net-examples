// Title: Create a timestamped digitally signed Excel workbook and save it under a new filename using Aspose.Cells for .NET (C#)
// Common Searches: how to add a digital signature to an .xlsx file with Aspose.Cells and keep the original workbook unchanged | C# code to sign an Excel workbook using a PFX certificate and save as a new file | Aspose.Cells save signed workbook with timestamped filename in .NET | preserve original Excel file while applying digital signature with Aspose.Cells | generate signed Excel file name automatically using Aspose.Cells C# example
// Tags: add digital signature Aspose.Cells C# | save signed workbook with timestamp Aspose.Cells | preserve original workbook after signing Aspose.Cells | load PFX certificate for Excel digital signature Aspose.Cells | Workbook.AddDigitalSignature usage example

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsDigitalSignatureDemo
{
    // The sample loads an existing OOXML workbook, reads a PFX certificate containing a private key, creates a DigitalSignature with signer details and a UTC timestamp, adds the signature via Workbook.AddDigitalSignature, and then saves the signed workbook as a new .xlsx file (either supplied or auto‑generated with a timestamp) so the original file remains unchanged.
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 1. Path to the source workbook (must be an OOXML format: .xlsx, .xlsm, etc.)
            // 2. Path to the PFX certificate file
            // 3. Password for the certificate
            // 4. (Optional) Path for the signed output workbook
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsDigitalSignatureDemo <sourceWorkbook> <certificatePfx> <certificatePassword> [signedWorkbook]");
                return;
            }

            string sourceWorkbookPath = args[0];
            string certificatePath = args[1];
            string certificatePassword = args[2];
            string signedWorkbookPath = args.Length >= 4 ? args[3] : GenerateSignedFileName(sourceWorkbookPath);

            try
            {
                // Validate source workbook existence
                if (!File.Exists(sourceWorkbookPath))
                {
                    Console.WriteLine($"Error: Source workbook not found at '{sourceWorkbookPath}'.");
                    return;
                }

                // Validate certificate existence
                if (!File.Exists(certificatePath))
                {
                    Console.WriteLine($"Error: Certificate file not found at '{certificatePath}'.");
                    return;
                }

                // Load the workbook
                using (Workbook workbook = new Workbook(sourceWorkbookPath))
                {
                    // Load the certificate
                    X509Certificate2 certificate = new X509Certificate2(certificatePath, certificatePassword);
                    if (!certificate.HasPrivateKey)
                    {
                        Console.WriteLine("Error: The provided certificate does not contain a private key required for signing.");
                        return;
                    }

                    // Create a digital signature instance
                    DigitalSignature signature = new DigitalSignature(
                        certificate,
                        $"Signed by {Environment.UserName} on {DateTime.UtcNow:u}",
                        DateTime.UtcNow);

                    // Prepare a collection and add the signature
                    DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                    signatureCollection.Add(signature);

                    // Apply the digital signature to the workbook
                    workbook.AddDigitalSignature(signatureCollection);

                    // Save the signed workbook under a new filename
                    workbook.Save(signedWorkbookPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Successfully signed the workbook.");
                    Console.WriteLine($"Original file : {Path.GetFullPath(sourceWorkbookPath)}");
                    Console.WriteLine($"Signed file   : {Path.GetFullPath(signedWorkbookPath)}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static string GenerateSignedFileName(string originalPath)
        {
            string directory = Path.GetDirectoryName(originalPath) ?? Directory.GetCurrentDirectory();
            string baseName = Path.GetFileNameWithoutExtension(originalPath);
            string extension = Path.GetExtension(originalPath);
            string timestamp = DateTime.UtcNow.ToString("yyyyMMddTHHmmss");
            string newFileName = $"{baseName}_signed_{timestamp}{extension}";
            return Path.Combine(directory, newFileName);
        }
    }
}
