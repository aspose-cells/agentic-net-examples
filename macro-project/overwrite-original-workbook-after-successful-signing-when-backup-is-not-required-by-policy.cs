// Title: Overwrite the original Excel workbook after adding a digital signature with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells save signed workbook over original file without backup | How to replace an Excel file after applying AddDigitalSignature in .NET | Overwrite existing Excel workbook after digital signing using Aspose.Cells API | Save workbook to same path after digital signature in C# | Aspose.Cells AddDigitalSignature then Save without creating a copy
// Tags: DigitalSignatureCollection usage Aspose.Cells | Workbook.Save in‑place without backup | X509Certificate2 digital signing for Excel | signed workbook replacement Aspose.Cells | C# Excel digital signature workflow | no backup save option Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsDigitalSignature
{
    // The example loads an Excel workbook, reads an X509Certificate2, creates a DigitalSignature, adds it via a DigitalSignatureCollection, and then saves the workbook back to the same path, overwriting the original file without creating a backup. Errors are caught and the overwrite occurs only after successful signing.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: <program> <workbookPath> <certificatePath> <certificatePassword> [comment]");
                return;
            }

            string workbookPath = args[0];
            string certPath = args[1];
            string certPassword = args[2];
            string comment = args.Length >= 4 ? args[3] : "Signed by Aspose.Cells";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Load the certificate
                X509Certificate2 certificate = new X509Certificate2(certPath, certPassword);

                // Create a digital signature instance
                DigitalSignature signature = new DigitalSignature(certificate, comment, DateTime.Now);

                // Create a collection and add the signature
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(signature);

                // Apply the digital signature to the workbook
                workbook.AddDigitalSignature(signatureCollection);

                // Overwrite the original file (no backup)
                workbook.Save(workbookPath);

                Console.WriteLine("Workbook signed and saved successfully, original file overwritten.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the signing process:");
                Console.WriteLine(ex.Message);
                // No overwrite occurs because Save is only called after successful signing.
            }
        }
    }
}
