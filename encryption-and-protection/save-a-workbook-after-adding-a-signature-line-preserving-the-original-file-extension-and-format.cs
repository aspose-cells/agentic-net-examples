using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AddSignatureAndSave
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expected arguments:
            // 1. Input workbook file path (required)
            // 2. Certificate file path (PFX) (required for signing)
            // 3. Certificate password (optional, default empty)
            // 4. Signature comment (optional, default "Signed by Aspose.Cells")
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AddSignatureAndSave <inputWorkbook> <certificatePfx> [certificatePassword] [signatureComment]");
                return;
            }

            string inputPath = args[0];
            string certPath = args[1];
            string certPassword = args.Length >= 3 ? args[2] : string.Empty;
            string signatureComment = args.Length >= 4 ? args[3] : "Signed by Aspose.Cells";

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            if (!File.Exists(certPath))
            {
                Console.WriteLine($"Error: Certificate file \"{certPath}\" does not exist.");
                return;
            }

            // Determine the file extension (including the dot) and normalize it
            string extension = Path.GetExtension(inputPath).ToLowerInvariant();

            // Load the workbook
            Workbook workbook = null;
            try
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully. Detected format: {workbook.FileFormat}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // Only OOXML formats support digital signatures (XLSX, XLSM, XLSB)
            bool canSign = extension == ".xlsx" || extension == ".xlsm" || extension == ".xlsb";

            if (canSign)
            {
                try
                {
                    // Load the certificate (must contain a private key)
                    X509Certificate2 certificate = new X509Certificate2(certPath, certPassword);
                    Console.WriteLine($"Certificate \"{certPath}\" loaded successfully.");

                    // Create a digital signature instance
                    DigitalSignature digitalSignature = new DigitalSignature(certificate, signatureComment, DateTime.Now);

                    // Add the signature to a collection
                    DigitalSignatureCollection signatureCollection = new DigitalSignatureCollection();
                    signatureCollection.Add(digitalSignature);

                    // Attach the digital signature to the workbook
                    workbook.AddDigitalSignature(signatureCollection);
                    Console.WriteLine("Digital signature added to the workbook.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to add digital signature: {ex.Message}");
                    // Continue without signing – the workbook will still be saved
                }
            }
            else
            {
                Console.WriteLine($"The file format \"{extension}\" does not support digital signatures. The workbook will be saved unchanged.");
            }

            // Save the workbook preserving the original extension and format.
            // Using the same file path overwrites the original file.
            try
            {
                // Aspose.Cells infers the format from the file extension when using Save(string)
                workbook.Save(inputPath);
                Console.WriteLine($"Workbook saved successfully to \"{inputPath}\" preserving the original format.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
            finally
            {
                workbook?.Dispose();
            }
        }
    }
}