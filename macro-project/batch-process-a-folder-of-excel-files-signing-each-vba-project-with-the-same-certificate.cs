// Title: How to batch sign VBA projects in macro-enabled Excel workbooks with Aspose.Cells for .NET
// Common Searches: C# code to sign all VBA projects in a folder using Aspose.Cells | how to batch sign .xlsm and .xlsb workbooks with a digital certificate in .NET | Aspose.Cells example for programmatically signing macro-enabled Excel files | sign multiple Excel macro files using X509Certificate2 and Aspose.Cells
// Tags: Aspose.Cells batch VBA signing | sign macro-enabled workbook with X509Certificate2 | digital signature for Excel VBA projects | process multiple .xlsm files C# | save signed workbook preserving original format

using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace BatchVbaSigner
{
    // The sample iterates through a specified folder, filters for macro‑enabled extensions (.xlsm, .xlsb, .xls), loads each workbook with Aspose.Cells, checks for an existing VBA project, and signs it using a single X509Certificate2‑based DigitalSignature instance. Signed workbooks are saved either to an optional output directory or overwritten in place while preserving the original file format, and the console reports counts of processed, signed, skipped, and error files.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: BatchVbaSigner <inputFolder> <certificatePath> <certificatePassword> [outputFolder]");
                return;
            }

            string inputFolder = args[0];
            string certPath = args[1];
            string certPassword = args[2];
            string outputFolder = args.Length >= 4 ? args[3] : null;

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

            if (!string.IsNullOrEmpty(outputFolder) && !Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder '{outputFolder}'. {ex.Message}");
                    return;
                }
            }

            // Load the certificate once – it will be reused for all files.
            X509Certificate2 signingCertificate;
            try
            {
                signingCertificate = new X509Certificate2(certPath, certPassword);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: Failed to load certificate. {ex.Message}");
                return;
            }

            // Prepare the DigitalSignature object (the same instance can be reused)
            DigitalSignature digitalSignature = new DigitalSignature(signingCertificate, "Batch VBA Signing", DateTime.Now);

            // Supported extensions for VBA projects
            string[] supportedExtensions = new[] { ".xlsm", ".xlsb", ".xls" };

            string[] files = Directory.GetFiles(inputFolder);
            int processedCount = 0;
            int signedCount = 0;
            int skippedCount = 0;
            int errorCount = 0;

            foreach (string filePath in files)
            {
                string ext = Path.GetExtension(filePath);
                if (!supportedExtensions.Contains(ext, StringComparer.OrdinalIgnoreCase))
                {
                    // Not a macro-enabled workbook – skip
                    continue;
                }

                processedCount++;
                string fileName = Path.GetFileName(filePath);
                Console.WriteLine($"Processing: {fileName}");

                try
                {
                    // Verify the file still exists before loading
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine($"  File not found: {filePath}");
                        errorCount++;
                        continue;
                    }

                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Ensure there is a VBA project; if not, skip
                    if (workbook.VbaProject == null)
                    {
                        Console.WriteLine($"  No VBA project found. Skipping file.");
                        skippedCount++;
                        continue;
                    }

                    // Sign the VBA project
                    workbook.VbaProject.Sign(digitalSignature);

                    // Determine output path
                    string outputPath = !string.IsNullOrEmpty(outputFolder)
                        ? Path.Combine(outputFolder, fileName)
                        : filePath; // Overwrite original

                    // Save using the same format as the source
                    SaveFormat format = GetSaveFormatFromExtension(ext);
                    workbook.Save(outputPath, format);

                    Console.WriteLine($"  Signed and saved to: {outputPath}");
                    signedCount++;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing '{fileName}': {ex.Message}");
                    errorCount++;
                }
            }

            Console.WriteLine();
            Console.WriteLine("Batch processing completed.");
            Console.WriteLine($"  Total files examined: {processedCount}");
            Console.WriteLine($"  Successfully signed: {signedCount}");
            Console.WriteLine($"  Skipped (no VBA project): {skippedCount}");
            Console.WriteLine($"  Errors: {errorCount}");
        }

        private static SaveFormat GetSaveFormatFromExtension(string extension)
        {
            switch (extension.ToLowerInvariant())
            {
                case ".xlsm":
                    return SaveFormat.Xlsm;
                case ".xlsb":
                    return SaveFormat.Xlsb;
                case ".xls":
                    return SaveFormat.Excel97To2003;
                default:
                    // Default to Xlsx if unknown – caller should have filtered already
                    return SaveFormat.Xlsx;
            }
        }
    }
}
