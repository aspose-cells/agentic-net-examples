// Title: Batch sign Excel, CSV, and other workbook files with a PFX certificate using Aspose.Cells for .NET and log verification results to the console
// Common Searches: C# code to apply a digital signature to multiple Excel files with Aspose.Cells and display success or failure in the console | How to verify Aspose.Cells workbook digital signature after saving in a batch process | Batch signing of .xlsx, .xlsm, .csv files using a PFX certificate with Aspose.Cells .NET | Console output for digital signature verification of each workbook using Aspose.Cells | Automate signing of workbooks in a folder with Aspose.Cells and log results per file
// Tags: batch digital signature Aspose.Cells .NET | sign Excel workbooks with PFX certificate | verify workbook signature after save Aspose.Cells | console logging of signature verification results | process multiple workbook files Aspose.Cells

using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;
using System.Security.Cryptography.X509Certificates;

namespace AsposeCellsDigitalSignatureDemo
{
    // The example iterates through supported workbook files in a specified folder, loads each workbook with Aspose.Cells, attaches a digital signature using a provided PFX certificate, saves the signed copy, reloads it to verify the signature, and writes a success, failure, or error message to the console for every processed workbook.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the directory containing workbooks to sign.<br/>
        /// args[1] - Full path to the PFX certificate file.<br/>
        /// args[2] - Password for the PFX certificate.<br/>
        /// (Optional) args[3] - Output directory for signed workbooks. If omitted, a subfolder "Signed" will be created under the input directory.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsDigitalSignatureDemo <inputFolder> <certificate.pfx> <pfxPassword> [outputFolder]");
                return;
            }

            string inputFolder = args[0];
            string certPath = args[1];
            string certPassword = args[2];
            string outputFolder = args.Length >= 4 ? args[3] : Path.Combine(inputFolder, "Signed");

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder does not exist: {inputFolder}");
                return;
            }

            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Error: Certificate file not found: {certPath}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Load the certificate (contains private key)
            X509Certificate2 certificate;
            try
            {
                certificate = new X509Certificate2(certPath, certPassword);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading certificate: {ex.Message}");
                return;
            }

            // Supported workbook extensions
            var supportedExtensions = new HashSet<string>(StringComparer.OrdinalIgnoreCase)
            {
                ".xlsx", ".xls", ".xlsm", ".xlsb", ".ods", ".csv"
            };

            string[] files = Directory.GetFiles(inputFolder);
            foreach (string filePath in files)
            {
                string ext = Path.GetExtension(filePath);
                if (!supportedExtensions.Contains(ext))
                {
                    // Skip unsupported files
                    continue;
                }

                string fileName = Path.GetFileName(filePath);
                string signedFilePath = Path.Combine(outputFolder,
                    Path.GetFileNameWithoutExtension(fileName) + "_signed" + ext);

                try
                {
                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Create a digital signature
                    DigitalSignature signature = new DigitalSignature(
                        certificate,
                        $"Signed by {Environment.UserName}",
                        DateTime.UtcNow);

                    // Add signature to a collection
                    DigitalSignatureCollection signatures = new DigitalSignatureCollection();
                    signatures.Add(signature);

                    // Attach the signature collection to the workbook
                    workbook.SetDigitalSignature(signatures);

                    // Save signed workbook
                    workbook.Save(signedFilePath, SaveFormat.Auto);

                    // Verify the signature by reloading the saved file
                    Workbook signedWorkbook = new Workbook(signedFilePath);
                    DigitalSignatureCollection loadedSignatures = signedWorkbook.GetDigitalSignature();

                    bool anyValid = false;
                    foreach (DigitalSignature ds in loadedSignatures)
                    {
                        if (ds.IsValid)
                        {
                            anyValid = true;
                            break;
                        }
                    }

                    if (anyValid)
                    {
                        Console.WriteLine($"[SUCCESS] {fileName} signed and verified successfully.");
                    }
                    else
                    {
                        Console.WriteLine($"[FAILURE] {fileName} signed but verification failed (no valid signatures).");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[ERROR] {fileName} - Exception during signing: {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}
