using System;
using System.IO;
using System.Collections.Generic;
using System.Threading.Tasks;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsAsyncSigning
{
    class Program
    {
        /// <summary>
        /// Asynchronously signs a single workbook and saves the signed copy.
        /// </summary>
        /// <param name="inputPath">Full path to the source workbook.</param>
        /// <param name="outputPath">Full path where the signed workbook will be saved.</param>
        /// <param name="certificate">X509Certificate2 used for signing.</param>
        /// <param name="comments">Comment text stored with the signature.</param>
        /// <returns>A Task representing the asynchronous operation.</returns>
        private static async Task SignWorkbookAsync(string inputPath, string outputPath, X509Certificate2 certificate, string comments)
        {
            // Validate input arguments early
            if (string.IsNullOrWhiteSpace(inputPath))
                throw new ArgumentException("Input path must be provided.", nameof(inputPath));
            if (string.IsNullOrWhiteSpace(outputPath))
                throw new ArgumentException("Output path must be provided.", nameof(outputPath));
            if (certificate == null)
                throw new ArgumentNullException(nameof(certificate));

            // Ensure the source file exists
            if (!File.Exists(inputPath))
                throw new FileNotFoundException($"Source workbook not found: {inputPath}");

            await Task.Run(() =>
            {
                // Load the workbook from disk
                Workbook workbook = new Workbook(inputPath);

                // Create a digital signature instance using the supplied certificate
                DigitalSignature signature = new DigitalSignature(
                    certificate,
                    comments,
                    DateTime.UtcNow);

                // Optionally set XAdES type if required (uncomment the next line)
                // signature.XAdESType = XAdESType.XAdES;

                // Assemble the signature collection and attach it to the workbook
                DigitalSignatureCollection signatures = new DigitalSignatureCollection();
                signatures.Add(signature);
                workbook.SetDigitalSignature(signatures);

                // Save the signed workbook to the designated output location
                workbook.Save(outputPath, SaveFormat.Xlsx);
            });
        }

        /// <summary>
        /// Entry point of the program. Executes signing of multiple workbooks concurrently.
        /// </summary>
        /// <param name="args">Command‑line arguments (not used).</param>
        /// <returns>A Task representing the asynchronous execution of Main.</returns>
        static async Task Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Configuration section – adjust these values to match your environment
                // -----------------------------------------------------------------
                string certificatePath = "certificate.pfx";          // Path to the .pfx certificate file
                string certificatePassword = "yourPassword";        // Password for the .pfx file
                string commentsTemplate = "Signed asynchronously on {0}"; // Comment format

                // List of workbooks to be signed. Ensure these files exist in the working directory.
                List<string> sourceWorkbooks = new List<string>
                {
                    "Workbook1.xlsx",
                    "Workbook2.xlsx",
                    "Workbook3.xlsx",
                    "Workbook4.xlsx"
                };

                // -----------------------------------------------------------------
                // Load the signing certificate once (thread‑safe for read‑only operations)
                // -----------------------------------------------------------------
                if (!File.Exists(certificatePath))
                    throw new FileNotFoundException($"Certificate file not found: {certificatePath}");

                X509Certificate2 signingCertificate = new X509Certificate2(certificatePath, certificatePassword);

                // -----------------------------------------------------------------
                // Prepare and launch asynchronous signing tasks
                // -----------------------------------------------------------------
                List<Task> signingTasks = new List<Task>();
                int index = 1;

                foreach (string sourcePath in sourceWorkbooks)
                {
                    string fileName = Path.GetFileNameWithoutExtension(sourcePath);
                    string directory = Path.GetDirectoryName(sourcePath) ?? Directory.GetCurrentDirectory();
                    string signedFileName = $"Signed_{fileName}.xlsx";
                    string outputPath = Path.Combine(directory, signedFileName);

                    string comments = string.Format(commentsTemplate, DateTime.UtcNow.ToString("u"));

                    // Capture loop variables correctly
                    string capturedSource = sourcePath;
                    string capturedOutput = outputPath;
                    string capturedComments = comments;
                    int capturedIndex = index++;

                    Task task = Task.Run(async () =>
                    {
                        try
                        {
                            Console.WriteLine($"[Task {capturedIndex}] Starting signing of '{capturedSource}'.");
                            await SignWorkbookAsync(capturedSource, capturedOutput, signingCertificate, capturedComments);
                            Console.WriteLine($"[Task {capturedIndex}] Successfully signed and saved to '{capturedOutput}'.");
                        }
                        catch (Exception ex)
                        {
                            Console.Error.WriteLine($"[Task {capturedIndex}] Error processing '{capturedSource}': {ex.Message}");
                            // Rethrow to propagate to Task.WhenAll if you want the program to fail fast
                            throw;
                        }
                    });

                    signingTasks.Add(task);
                }

                // Wait for all signing operations to complete
                await Task.WhenAll(signingTasks);

                Console.WriteLine("All workbooks have been signed successfully.");
            }
            catch (Exception ex)
            {
                // Global exception handler – ensures no failure is silently ignored
                Console.Error.WriteLine($"Fatal error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}