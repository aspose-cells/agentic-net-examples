// Title: C# example: Sign an Excel workbook with Aspose.Cells using a PFX certificate and handle errors with try‑catch logging
// Common Searches: how to add a digital signature to an Excel file with Aspose.Cells and catch signing errors in C# | C# try-catch pattern for Aspose.Cells workbook signing with PFX certificate | logging stack trace and inner exception when signing an XLSX using Aspose.Cells | Aspose.Cells digital signature failure handling and error reporting in .NET | verify certificate file existence before signing Excel workbook with Aspose.Cells C#
// Tags: Aspose.Cells workbook digital signature with PFX | C# try-catch error handling for Excel signing | log signing exception details Aspose.Cells | certificate file validation Aspose.Cells C# | digital signature collection usage Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsSigningDemo
{
    // The sample loads an XLSX workbook and a PFX certificate, creates a DigitalSignature with an optional reason, adds it to a DigitalSignatureCollection, and applies it to the workbook. Both the signing call and the overall process are wrapped in nested try‑catch blocks that log error messages, stack traces, and inner exception details before exiting with an error code.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input workbook and the digital certificate (PFX file)
            // Adjust these paths to point to valid files on your system.
            string inputWorkbookPath = "input.xlsx";
            string outputSignedWorkbookPath = "signed_output.xlsx";
            string certificatePath = "cert.pfx";
            string certificatePassword = "yourPassword"; // Replace with the actual password for the PFX file

            // Optional signing metadata
            string signingReason = "Document approval";

            try
            {
                // Verify that required files exist; if not, log and exit gracefully.
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.WriteLine($"Input workbook not found: {inputWorkbookPath}");
                    return;
                }

                if (!File.Exists(certificatePath))
                {
                    Console.WriteLine($"Certificate file not found: {certificatePath}");
                    return;
                }

                // Load the workbook that needs to be signed
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Load the certificate
                X509Certificate2 certificate = new X509Certificate2(certificatePath, certificatePassword);

                // Create a digital signature
                DigitalSignature digitalSignature = new DigitalSignature(certificate, signingReason, DateTime.Now);

                // Add the signature to a collection and apply it to the workbook
                DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                signatureCollection.Add(digitalSignature);

                try
                {
                    workbook.AddDigitalSignature(signatureCollection);
                }
                catch (Exception signEx)
                {
                    Console.WriteLine("Failed to add digital signature to the workbook.");
                    Console.WriteLine($"Error: {signEx.Message}");
                    throw; // Re‑throw to be caught by outer handler
                }

                // Save the signed workbook
                workbook.Save(outputSignedWorkbookPath, SaveFormat.Xlsx);

                Console.WriteLine("Workbook signed successfully and saved to: " + outputSignedWorkbookPath);
            }
            catch (Exception ex)
            {
                // Log detailed error information
                Console.WriteLine("An error occurred during the signing process.");
                Console.WriteLine("Error Message: " + ex.Message);
                Console.WriteLine("Stack Trace: " + ex.StackTrace);

                if (ex.InnerException != null)
                {
                    Console.WriteLine("Inner Exception Message: " + ex.InnerException.Message);
                    Console.WriteLine("Inner Exception Stack Trace: " + ex.InnerException.StackTrace);
                }

                Environment.Exit(1);
            }
        }
    }
}
