// Title: Sign an XLSM workbook’s VBA project from a MemoryStream and save the signed file using Aspose.Cells for .NET
// Common Searches: c# load xlsm from memory stream and sign VBA project with Aspose.Cells | how to digitally sign an Excel macro workbook using Aspose.Cells .NET | save signed VBA project back to memory stream in Aspose.Cells | verify VBA project signature after saving with Aspose.Cells C# | Aspose.Cells sign macro project using X509Certificate2
// Tags: load xlsm workbook from memory stream Aspose.Cells | vba project digital signature Aspose.Cells | save signed workbook to memory stream C# | verify vba macro signature Aspose.Cells | X509Certificate2 VBA signing Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSigning
{
    // The example reads an XLSM file into a MemoryStream, loads it into an Aspose.Cells Workbook, accesses its VbaProject, applies a digital signature using an X509Certificate2, saves the signed workbook to another MemoryStream (and optionally to a file), and then reloads the stream to confirm that the VBA project is signed and the signature is valid.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // Validate and parse command‑line arguments
                // -----------------------------------------------------------------
                if (args.Length < 3)
                {
                    Console.WriteLine("Usage: AsposeCellsVbaSigning <source.xlsm> <certificate.pfx> <certPassword> [signed_output.xlsm]");
                    return;
                }

                string sourcePath = args[0];
                string certPath   = args[1];
                string certPwd    = args[2];
                string outputPath = args.Length >= 4 ? args[3] : Path.Combine(
                                        Path.GetDirectoryName(sourcePath) ?? "",
                                        Path.GetFileNameWithoutExtension(sourcePath) + "_signed.xlsm");

                if (!File.Exists(sourcePath))
                    throw new FileNotFoundException($"Source workbook not found: {sourcePath}");

                if (!File.Exists(certPath))
                    throw new FileNotFoundException($"Certificate file not found: {certPath}");

                // -----------------------------------------------------------------
                // Load the source workbook into a memory stream
                // -----------------------------------------------------------------
                byte[] sourceBytes = File.ReadAllBytes(sourcePath);
                using (MemoryStream inputStream = new MemoryStream(sourceBytes))
                {
                    // Load workbook from the memory stream
                    Workbook workbook = new Workbook(inputStream);

                    // -----------------------------------------------------------------
                    // Access the VBA project
                    // -----------------------------------------------------------------
                    VbaProject vbaProject = workbook.VbaProject;
                    if (vbaProject == null)
                        throw new InvalidOperationException("The workbook does not contain a VBA project.");

                    Console.WriteLine($"VBA Project Name: {vbaProject.Name}");
                    Console.WriteLine($"Is already signed? {vbaProject.IsSigned}");

                    // -----------------------------------------------------------------
                    // Load the signing certificate
                    // -----------------------------------------------------------------
                    X509Certificate2 certificate = new X509Certificate2(certPath, certPwd);
                    if (!certificate.HasPrivateKey)
                        throw new InvalidOperationException("The provided certificate does not contain a private key required for signing.");

                    // -----------------------------------------------------------------
                    // Create a DigitalSignature instance
                    // -----------------------------------------------------------------
                    DigitalSignature signature = new DigitalSignature(
                                                    certificate,
                                                    "Signed by Aspose.Cells VBA signer",
                                                    DateTime.UtcNow);

                    // -----------------------------------------------------------------
                    // Sign the VBA project
                    // -----------------------------------------------------------------
                    vbaProject.Sign(signature);
                    Console.WriteLine("VBA project signed successfully.");

                    // -----------------------------------------------------------------
                    // Save the signed workbook back to a new memory stream
                    // -----------------------------------------------------------------
                    using (MemoryStream signedStream = new MemoryStream())
                    {
                        workbook.Save(signedStream, SaveFormat.Xlsm);
                        signedStream.Position = 0; // rewind for reading/writing

                        // Optionally write the signed workbook to a file for verification
                        File.WriteAllBytes(outputPath, signedStream.ToArray());
                        Console.WriteLine($"Signed workbook written to: {outputPath}");

                        // Verify the signature after saving
                        Workbook verifyWb = new Workbook(signedStream);
                        Console.WriteLine($"Verification - IsSigned: {verifyWb.VbaProject.IsSigned}");
                        Console.WriteLine($"Verification - IsValidSigned: {verifyWb.VbaProject.IsValidSigned}");
                    }
                }
            }
            catch (Exception ex)
            {
                // Do not hide failures – report the full exception details
                Console.Error.WriteLine("An error occurred during the signing process:");
                Console.Error.WriteLine(ex.ToString());
            }
        }
    }
}
