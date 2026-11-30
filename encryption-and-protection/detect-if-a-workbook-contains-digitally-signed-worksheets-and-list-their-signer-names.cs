// Title: Detect digitally signed worksheets and retrieve signer names using Aspose.Cells for .NET (C#)
// Common Searches: C# code to enumerate workbook digital signatures with Aspose.Cells | how to get signer name from Excel signature line using Aspose.Cells | retrieve VBA project certificate from an Excel file in .NET | list all signature lines in Excel worksheets with Aspose.Cells C# | check if an Excel workbook has a signed VBA project using Aspose.Cells | extract signer information from Aspose.Cells DigitalSignature collection
// Tags: workbook digital signature enumeration Aspose.Cells | signature line extraction from worksheet pictures C# | VBA project certificate retrieval Aspose.Cells | signer name extraction from DigitalSignature object | detect signed worksheets using Aspose.Cells | list workbook level digital signatures C#

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Drawing;
using System.Security.Cryptography.X509Certificates;

namespace DetectDigitalSignatures
{
    // The sample loads an Excel workbook with Aspose.Cells, enumerates any workbook‑level digital signatures and prints each signer’s name, comments, timestamp and validity, examines the VBA project for a signed certificate, and scans each worksheet’s pictures for signature lines, outputting the signer and title of each line found.
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Get the workbook path
            // ------------------------------------------------------------
            string workbookPath;

            if (args.Length > 0 && File.Exists(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.Write("Enter the full path to the Excel workbook: ");
                workbookPath = Console.ReadLine();

                if (string.IsNullOrWhiteSpace(workbookPath) || !File.Exists(workbookPath))
                {
                    Console.WriteLine("Invalid file path. Exiting.");
                    return;
                }
            }

            try
            {
                // ------------------------------------------------------------
                // 2. Load the workbook
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);

                // ------------------------------------------------------------
                // 3. Check for workbook‑level digital signatures
                // ------------------------------------------------------------
                DigitalSignatureCollection workbookSignatures = workbook.GetDigitalSignature();

                int signatureCount = 0;
                if (workbookSignatures != null)
                {
                    foreach (DigitalSignature _ in workbookSignatures)
                        signatureCount++;
                }

                if (signatureCount > 0)
                {
                    Console.WriteLine($"Workbook contains {signatureCount} digital signature(s):");
                    foreach (DigitalSignature sig in workbookSignatures)
                    {
                        string signer = GetSignerName(sig);
                        Console.WriteLine($"  - Signer: {signer}");
                        Console.WriteLine($"    Comments : {sig.Comments}");
                        Console.WriteLine($"    Sign Time: {sig.SignTime}");
                        Console.WriteLine($"    Is Valid : {sig.IsValid}");
                    }
                }
                else
                {
                    Console.WriteLine("No workbook‑level digital signatures were found.");
                }

                // ------------------------------------------------------------
                // 4. Check for signed VBA project (sometimes used to sign a sheet)
                // ------------------------------------------------------------
                if (workbook.VbaProject != null && workbook.VbaProject.IsSigned)
                {
                    Console.WriteLine("\nThe workbook contains a signed VBA project.");
                    byte[] rawData = workbook.VbaProject.CertRawData;
                    if (rawData != null && rawData.Length > 0)
                    {
                        // Load certificate from raw data (obsolete constructor is still functional)
                        X509Certificate2 vbaCert = new X509Certificate2(rawData);
                        Console.WriteLine($"  VBA Project Signer: {vbaCert.Subject}");
                        Console.WriteLine($"  VBA Project Valid : {workbook.VbaProject.IsValidSigned}");
                    }
                }
                else
                {
                    Console.WriteLine("\nNo signed VBA project detected.");
                }

                // ------------------------------------------------------------
                // 5. Scan worksheets for signature lines (via pictures)
                // ------------------------------------------------------------
                Console.WriteLine("\nScanning worksheets for signature lines...");
                bool anySignatureLine = false;

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    foreach (Picture picture in sheet.Pictures)
                    {
                        if (picture.SignatureLine != null)
                        {
                            anySignatureLine = true;
                            SignatureLine line = picture.SignatureLine;
                            Console.WriteLine($"Worksheet \"{sheet.Name}\" has a signature line:");
                            Console.WriteLine($"  Signer : {line.Signer}");
                            Console.WriteLine($"  Title  : {line.Title}");
                        }
                    }
                }

                if (!anySignatureLine)
                {
                    Console.WriteLine("No signature lines were found on any worksheet.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
            }
        }

        private static string GetSignerName(DigitalSignature signature)
        {
            if (signature == null)
                return "Unknown";

            // Prefer the certificate's Subject; fallback to Comments if no certificate.
            if (signature.Certificate != null)
            {
                try
                {
                    // Example: "CN=John Doe, O=Company, C=US"
                    string subject = signature.Certificate.Subject;
                    foreach (string part in subject.Split(','))
                    {
                        string trimmed = part.Trim();
                        if (trimmed.StartsWith("CN=", StringComparison.OrdinalIgnoreCase))
                        {
                            return trimmed.Substring(3);
                        }
                    }
                    return subject; // fallback to full subject
                }
                catch
                {
                    return signature.Certificate.Subject;
                }
            }

            return string.IsNullOrEmpty(signature.Comments) ? "Unknown" : signature.Comments;
        }
    }
}
