// Title: Sign a VBA project in a macro‑enabled Excel workbook loaded from a MemoryStream using Aspose.Cells for .NET
// Common Searches: how to sign VBA macros in an .xlsm file with Aspose.Cells C# | load Excel workbook from MemoryStream and apply digital signature to VBA project in C# | Aspose.Cells example for signing VBA project using X509Certificate2 | save signed macro-enabled workbook to MemoryStream with Aspose.Cells .NET | verify VBA project signature status after signing with Aspose.Cells
// Tags: sign VBA project Aspose.Cells .NET | load workbook from MemoryStream C# | save macro-enabled workbook to stream Aspose.Cells | digital signature X509Certificate2 Excel VBA | verify VBA project signing Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsVbaSigning
{
    // This example loads an Excel file into a MemoryStream, creates an Aspose.Cells Workbook, ensures a VBA project exists, loads an X509Certificate2, builds a DigitalSignature, signs the VBA project, checks the signing status, and then saves the signed macro‑enabled workbook back to a MemoryStream (optionally writing it to a file).
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsVbaSigning <sourceWorkbookPath> <certificatePath> <certificatePassword> [outputWorkbookPath]");
                return;
            }

            string sourceWorkbookPath = args[0];
            string certificatePath = args[1];
            string certificatePassword = args[2];
            string outputWorkbookPath = args.Length >= 4 ? args[3] : Path.Combine(Path.GetDirectoryName(sourceWorkbookPath) ?? "", "Signed_" + Path.GetFileName(sourceWorkbookPath));

            // Validate source workbook existence
            if (!File.Exists(sourceWorkbookPath))
            {
                Console.WriteLine($"Error: Source workbook not found at '{sourceWorkbookPath}'.");
                return;
            }

            // Validate certificate existence
            if (!File.Exists(certificatePath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certificatePath}'.");
                return;
            }

            try
            {
                // Load the source workbook into a memory stream
                byte[] workbookBytes = File.ReadAllBytes(sourceWorkbookPath);
                using (MemoryStream inputStream = new MemoryStream(workbookBytes))
                {
                    // Load workbook from the memory stream
                    Workbook workbook = new Workbook(inputStream);
                    Console.WriteLine("Workbook loaded from memory stream.");

                    // Ensure the workbook contains a VBA project
                    VbaProject vbaProject = workbook.VbaProject;
                    if (vbaProject == null)
                    {
                        Console.WriteLine("The workbook does not contain a VBA project. Creating a macro-enabled workbook to host VBA.");
                        // Save as macro-enabled format and reload to get a VbaProject instance
                        using (MemoryStream tempStream = new MemoryStream())
                        {
                            workbook.Save(tempStream, SaveFormat.Xlsm);
                            tempStream.Position = 0;
                            workbook = new Workbook(tempStream);
                            vbaProject = workbook.VbaProject;
                        }
                    }

                    // Load the certificate (must contain a private key)
                    X509Certificate2 certificate = new X509Certificate2(certificatePath, certificatePassword, X509KeyStorageFlags.MachineKeySet);
                    Console.WriteLine($"Certificate loaded. Subject: {certificate.Subject}");

                    // Create a DigitalSignature instance
                    DigitalSignature digitalSignature = new DigitalSignature(certificate, "Signed by Aspose.Cells VBA signing demo", DateTime.UtcNow);
                    Console.WriteLine("DigitalSignature object created.");

                    // Sign the VBA project
                    vbaProject.Sign(digitalSignature);
                    Console.WriteLine("VBA project signed.");

                    // Verify signing status
                    Console.WriteLine($"IsSigned: {vbaProject.IsSigned}");
                    Console.WriteLine($"IsValidSigned: {vbaProject.IsValidSigned}");

                    // Save the signed workbook back to a new memory stream
                    using (MemoryStream outputStream = new MemoryStream())
                    {
                        workbook.Save(outputStream, SaveFormat.Xlsm);
                        Console.WriteLine("Signed workbook saved to output memory stream.");

                        // Optionally write the signed workbook to a file for inspection
                        File.WriteAllBytes(outputWorkbookPath, outputStream.ToArray());
                        Console.WriteLine($"Signed workbook written to file: {outputWorkbookPath}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
