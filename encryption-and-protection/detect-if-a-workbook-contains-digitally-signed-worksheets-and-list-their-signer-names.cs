using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using Aspose.Cells.Vba;
using Aspose.Cells.Drawing;

class Program
{
    static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <excel-file-path>");
            return;
        }

        string filePath = args[0];

        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found - {filePath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(filePath);
            bool anySignatureFound = false;

            // 1. Check workbook level digital signatures
            DigitalSignatureCollection workbookSignatures = workbook.GetDigitalSignature();

            if (workbookSignatures != null)
            {
                foreach (DigitalSignature sig in workbookSignatures)
                {
                    anySignatureFound = true;
                    Console.WriteLine("Workbook digital signature found:");
                    Console.WriteLine($"  - Signer: {GetSignerName(sig)}");
                }
            }

            // 2. Check VBA project signature (if any)
            try
            {
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject != null && vbaProject.IsSigned)
                {
                    anySignatureFound = true;
                    Console.WriteLine("VBA project is digitally signed.");

                    byte[] rawData = vbaProject.CertRawData;
                    if (rawData != null && rawData.Length > 0)
                    {
                        // Load certificate from raw data (using legacy constructor for simplicity)
                        X509Certificate2 vbaCert = new X509Certificate2(rawData);
                        Console.WriteLine($"  - VBA Signer: {vbaCert.Subject}");
                    }
                    else
                    {
                        Console.WriteLine("  - VBA certificate raw data is empty.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing VBA project: {ex.Message}");
            }

            // 3. Check for signature lines embedded in worksheets
            try
            {
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    foreach (Picture pic in ws.Pictures)
                    {
                        if (pic.SignatureLine != null)
                        {
                            anySignatureFound = true;
                            string signer = pic.SignatureLine.Signer ?? "Unknown";
                            Console.WriteLine($"Worksheet \"{ws.Name}\" contains a signature line:");
                            Console.WriteLine($"  - Signer: {signer}");
                        }
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing signature lines: {ex.Message}");
            }

            if (!anySignatureFound)
            {
                Console.WriteLine("No digital signatures were found in the workbook.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
        }
    }

    /// <summary>
    /// Extracts a readable signer name from a DigitalSignature object.
    /// </summary>
    private static string GetSignerName(DigitalSignature signature)
    {
        if (signature == null)
            return "Unknown";

        try
        {
            X509Certificate2 cert = signature.Certificate;
            if (cert != null)
                return cert.Subject;
        }
        catch
        {
            // ignore and fall back
        }

        // Fallback to comments if certificate is not available
        return !string.IsNullOrEmpty(signature.Comments) ? signature.Comments : "Unknown";
    }
}