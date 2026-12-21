// Title: Export a signed VBA project certificate to a password‑protected PFX file using Aspose.Cells for .NET (C#)
// Common Searches: how to extract a signed VBA project's certificate from an Excel macro workbook using Aspose.Cells C# | C# Aspose.Cells export VBA project certificate to PFX with password | save VBA macro certificate as PKCS#12 file using Aspose.Cells .NET | retrieve CertRawData from VbaProject and create password protected PFX in C# | export signed macro workbook certificate to .pfx using Aspose.Cells library
// Tags: Aspose.Cells VBA certificate to PKCS12 | C# extract signed VBA project certificate | create password protected PFX from Excel macro | VbaProject CertRawData retrieval Aspose | X509Certificate2 export PFX .NET

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace ExportVbaCertificate
{
    // The example loads a macro‑enabled workbook with Aspose.Cells, verifies that the VBA project is signed, extracts the certificate's raw DER data via VbaProject.CertRawData, creates an X509Certificate2 object, and exports it as a password‑protected PFX/PKCS#12 file to a user‑specified location, handling missing files, directory creation, and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect three arguments: input workbook, output PFX file, PFX password
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ExportVbaCertificate.exe <inputWorkbookPath> <outputPfxPath> <pfxPassword>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string pfxPassword = args[2];

            // Verify input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputPath}'.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook (must be a macro‑enabled format to contain a VBA project)
                Workbook workbook = new Workbook(inputPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Verify that the VBA project is signed
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project is not signed. No certificate to export.");
                    return;
                }

                // Retrieve the raw certificate data (DER‑encoded X.509)
                byte[] certRawData = vbaProject.CertRawData;
                if (certRawData == null || certRawData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is empty.");
                    return;
                }

                // Load the certificate from the raw data
                X509Certificate2 certificate = new X509Certificate2(certRawData);

                // Export the certificate (including any private key if present) to a PFX/PKCS#12 blob
                byte[] pfxData = certificate.Export(X509ContentType.Pfx, pfxPassword);

                // Write the PFX file
                File.WriteAllBytes(outputPath, pfxData);
                Console.WriteLine($"Certificate exported successfully to '{outputPath}'.");
                Console.WriteLine($"PFX password: '{pfxPassword}' (keep it safe).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the export process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
