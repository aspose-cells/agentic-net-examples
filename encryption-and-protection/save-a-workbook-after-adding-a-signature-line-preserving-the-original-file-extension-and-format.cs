// Title: Add a digital signature to an Excel workbook and save it with the original file extension using Aspose.Cells for .NET
// Common Searches: C# how to sign an existing XLSX file with a PFX certificate using Aspose.Cells and keep the same file format | Aspose.Cells .NET save signed workbook preserving original extension | Programmatically add a digital signature to an Excel workbook and output a _signed file without format conversion | Detect workbook format and apply digital signature only to OOXML files with Aspose.Cells C# example | Load an Excel file, sign it, and save it as the same type using Aspose.Cells
// Tags: digital signature addition with Aspose.Cells C# | preserve workbook format on save Aspose.Cells | sign XLSX workbook using PFX certificate | output signed Excel file with original extension | OOXML digital signing Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

// The example loads a workbook, detects its format, optionally adds a digital signature using a provided PFX certificate for OOXML files (XLSX, XLSB), builds an output path that appends "_signed" while retaining the original extension, and saves the workbook preserving its original format.
class Program
{
    static void Main(string[] args)
    {
        // ------------------------------------------------------------
        // Expected arguments:
        //   0 - Path to the source workbook (required)
        //   1 - Path to a PFX certificate file (optional, needed for signing)
        //   2 - Password for the PFX certificate (optional)
        // ------------------------------------------------------------
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <inputWorkbookPath> [certificatePath] [certificatePassword]");
            return;
        }

        string inputPath = args[0];
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: File not found -> {inputPath}");
            return;
        }

        string certPath = args.Length > 1 ? args[1] : null;
        string certPassword = args.Length > 2 ? args[2] : null;

        try
        {
            // Load the workbook preserving its original format
            Workbook workbook = new Workbook(inputPath);
            Console.WriteLine($"Loaded workbook: {inputPath}");
            Console.WriteLine($"Detected format: {workbook.FileFormat}");

            // Digital signatures are only supported for OOXML formats (XLSX, XLSB)
            bool canSign = workbook.FileFormat == FileFormatType.Xlsx ||
                            workbook.FileFormat == FileFormatType.Xlsb;

            if (canSign && !string.IsNullOrEmpty(certPath) && File.Exists(certPath))
            {
                // Load the certificate (must contain a private key)
                X509Certificate2 certificate = new X509Certificate2(certPath, certPassword);
                Console.WriteLine($"Certificate loaded: {certPath}");

                // Create a digital signature instance
                DigitalSignature signature = new DigitalSignature(
                    certificate,
                    "Signed by Aspose.Cells demo",
                    DateTime.UtcNow);

                // Add the signature to a collection and attach it to the workbook
                DigitalSignatureCollection collection = new DigitalSignatureCollection();
                collection.Add(signature);
                workbook.AddDigitalSignature(collection);
                Console.WriteLine("Digital signature added to the workbook.");
            }
            else if (!canSign)
            {
                Console.WriteLine("The workbook format does not support digital signatures. Skipping signing step.");
            }
            else
            {
                Console.WriteLine("Certificate not provided or not found. Skipping digital signature.");
            }

            // Build output file name: same extension, same directory, suffix "_signed"
            string directory = Path.GetDirectoryName(inputPath);
            string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
            string extension = Path.GetExtension(inputPath);
            string outputPath = Path.Combine(directory, $"{fileNameWithoutExt}_signed{extension}");

            // Save the workbook; Aspose.Cells infers the format from the file extension
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved preserving original format: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
