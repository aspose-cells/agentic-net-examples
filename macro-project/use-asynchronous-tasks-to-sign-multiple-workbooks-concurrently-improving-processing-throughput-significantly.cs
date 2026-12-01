// Title: Asynchronously sign a batch of .xlsx workbooks with Aspose.Cells for .NET using Task.WhenAll
// Common Searches: how to digitally sign multiple Excel files in parallel with Aspose.Cells C# | async batch signing of .xlsx workbooks using X509Certificate2 and Aspose.Cells | C# example of Task.WhenAll for applying digital signatures to Excel workbooks | sign all Excel files in a folder concurrently with Aspose.Cells DigitalSignature | reuse a PFX certificate for signing many workbooks in a C# async loop
// Tags: asynchronous digital signing with Aspose.Cells | batch processing of .xlsx files using Task.WhenAll | reuse X509Certificate2 for multiple workbook signatures | Aspose.Cells DigitalSignatureCollection usage | C# concurrent workbook signing pattern

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsConcurrentSigning
{
    // The sample loads a PFX certificate once, enumerates all .xlsx files in a specified input folder, and creates an asynchronous task for each workbook. Each task loads the workbook, builds a DigitalSignature with the certificate, adds it to a DigitalSignatureCollection, applies the signature via SetDigitalSignature, and saves the signed file to an output folder. All tasks are awaited together with Task.WhenAll, enabling concurrent signing and improved throughput.
    class Program
    {
        static async Task Main(string[] args)
        {
            // Resolve arguments with sensible defaults
            string inputFolder = args.Length > 0 ? args[0] : "Input";
            string outputFolder = args.Length > 1 ? args[1] : "Signed";
            string certPath = args.Length > 2 ? args[2] : "certificate.pfx";
            string certPassword = args.Length > 3 ? args[3] : string.Empty;

            // Validate folders
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            Directory.CreateDirectory(outputFolder);

            // Load the signing certificate once
            X509Certificate2 signingCertificate;
            try
            {
                signingCertificate = new X509Certificate2(certPath, certPassword);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to load certificate from '{certPath}': {ex.Message}");
                return;
            }

            // Gather workbook files
            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in '{inputFolder}'.");
                return;
            }

            // Prepare signing tasks
            List<Task> signingTasks = new List<Task>();
            foreach (string inputPath in workbookFiles)
            {
                string fileName = Path.GetFileNameWithoutExtension(inputPath);
                string outputPath = Path.Combine(outputFolder, $"{fileName}_signed.xlsx");
                signingTasks.Add(SignWorkbookAsync(inputPath, outputPath, signingCertificate));
            }

            // Run all tasks concurrently
            try
            {
                await Task.WhenAll(signingTasks);
                Console.WriteLine("All workbooks have been processed.");
            }
            catch (AggregateException aggEx)
            {
                foreach (var ex in aggEx.InnerExceptions)
                {
                    Console.Error.WriteLine($"Error: {ex.Message}");
                }
            }
        }

        /// <summary>
        /// Signs a single workbook using the provided X509 certificate.
        /// The operation is performed on a background thread to avoid blocking the caller.
        /// </summary>
        /// <param name="inputPath">Full path to the source workbook.</param>
        /// <param name="outputPath">Full path where the signed workbook will be saved.</param>
        /// <param name="certificate">Certificate used for signing.</param>
        private static async Task SignWorkbookAsync(string inputPath, string outputPath, X509Certificate2 certificate)
        {
            await Task.Run(() =>
            {
                try
                {
                    // Load workbook
                    Workbook workbook = new Workbook(inputPath);

                    // Create a digital signature instance
                    DigitalSignature signature = new DigitalSignature(
                        certificate,
                        $"Signed by {certificate.Subject}",
                        DateTime.UtcNow);

                    // Optional: set XAdES type if required
                    // signature.XAdESType = XAdESType.XAdES;

                    // Assemble the signature collection
                    DigitalSignatureCollection signatures = new DigitalSignatureCollection();
                    signatures.Add(signature);

                    // Apply the signature to the workbook
                    workbook.SetDigitalSignature(signatures);

                    // Save the signed workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Successfully signed: {Path.GetFileName(inputPath)} -> {Path.GetFileName(outputPath)}");
                }
                catch (Exception ex)
                {
                    // Propagate the exception so that the caller can see which file failed
                    throw new InvalidOperationException($"Failed to sign workbook '{inputPath}': {ex.Message}", ex);
                }
            });
        }
    }
}
