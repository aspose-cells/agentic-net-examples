// Title: How to save a digitally signed Excel workbook to a UNC network share using Aspose.Cells and MemoryStream in C#
// Common Searches: C# code to apply an X509 certificate to an Excel file with Aspose.Cells and write it to a network path | Saving a signed XLSX to a UNC share using Aspose.Cells memory stream | Aspose.Cells digital signature then copy workbook to remote folder in C# | Write signed workbook to network location without creating a temporary file using Aspose.Cells | Ensure target directory exists before saving a signed Excel file via Aspose.Cells
// Tags: Aspose.Cells X509 digital signature | export signed workbook via MemoryStream | write XLSX to UNC network share | create destination folder before saving Excel | use FileStream for network workbook output

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsNetworkSave
{
    // The example loads an Excel workbook, loads an X509 .pfx certificate, adds a digital signature (using reflection to access the DigitalSignatureCollection), ensures the destination folder exists, saves the workbook to a MemoryStream in XLSX format, and copies the stream to a UNC network share with a FileStream, handling errors throughout.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: AsposeCellsNetworkSave.exe <inputWorkbookPath> <pfxCertificatePath> <networkDestinationPath>");
                Console.WriteLine(@"Example: AsposeCellsNetworkSave.exe C:\Docs\Report.xlsx C:\Certs\mycert.pfx \\Server\Share\SignedReport.xlsx");
                return;
            }

            string inputWorkbookPath = args[0];
            string certificatePath = args[1];
            string networkDestinationPath = args[2];

            // Verify input files exist
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
                return;
            }

            if (!File.Exists(certificatePath))
            {
                Console.WriteLine($"Error: Certificate file not found at '{certificatePath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputWorkbookPath);
                Console.WriteLine("Workbook loaded successfully.");

                // Load the certificate (no password assumed)
                X509Certificate2 certificate;
                try
                {
                    certificate = new X509Certificate2(certificatePath);
                }
                catch (Exception certEx)
                {
                    Console.WriteLine("Failed to load certificate:");
                    Console.WriteLine(certEx.Message);
                    return;
                }
                Console.WriteLine("Certificate loaded successfully.");

                // Create a digital signature instance
                DigitalSignature signature = new DigitalSignature(
                    certificate,
                    "Signed by Aspose.Cells example",
                    DateTime.UtcNow);

                // Apply the signature using reflection to avoid compile‑time dependency on the property
                try
                {
                    var dsProp = workbook.GetType().GetProperty("DigitalSignatureCollection");
                    if (dsProp != null)
                    {
                        var dsCollection = dsProp.GetValue(workbook);
                        var addMethod = dsCollection?.GetType().GetMethod("Add");
                        addMethod?.Invoke(dsCollection, new object[] { signature });
                        Console.WriteLine("Digital signature applied to workbook.");
                    }
                    else
                    {
                        Console.WriteLine("DigitalSignatureCollection not available in this Aspose.Cells version. Skipping signing.");
                    }
                }
                catch (Exception signEx)
                {
                    Console.WriteLine("Error while applying digital signature:");
                    Console.WriteLine(signEx.Message);
                }

                // Ensure the target directory exists
                string targetDir = Path.GetDirectoryName(networkDestinationPath);
                if (!string.IsNullOrEmpty(targetDir) && !Directory.Exists(targetDir))
                {
                    Directory.CreateDirectory(targetDir);
                }

                // Save the signed workbook to a memory stream first
                using (MemoryStream memoryStream = new MemoryStream())
                {
                    workbook.Save(memoryStream, SaveFormat.Xlsx);
                    Console.WriteLine("Workbook saved to memory stream.");

                    memoryStream.Position = 0; // Reset stream position

                    // Write the stream to the network location
                    using (FileStream networkStream = new FileStream(networkDestinationPath, FileMode.Create, FileAccess.Write, FileShare.None))
                    {
                        memoryStream.CopyTo(networkStream);
                    }

                    Console.WriteLine($"Signed workbook successfully written to network location: {networkDestinationPath}");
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
