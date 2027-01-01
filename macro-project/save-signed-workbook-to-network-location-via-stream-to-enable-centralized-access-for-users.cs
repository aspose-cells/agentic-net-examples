// Title: Save a digitally signed macro‑enabled Excel workbook to a UNC network share with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells sign VBA project and write the .xlsm file to a network share | how to save a signed macro‑enabled workbook to a UNC path using Aspose.Cells | Aspose.Cells example loading X509Certificate2 to digitally sign a workbook VBA project | using FileStream with Aspose.Cells to store a signed Excel file on a shared folder | convert regular workbook to .xlsm before applying digital signature with Aspose.Cells
// Tags: Aspose.Cells VBA digital signature | save signed xlsm to UNC share | C# FileStream workbook.Save network location | macro‑enabled workbook conversion Aspose.Cells | X509Certificate2 signing Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace SaveSignedWorkbook
{
    // The sample loads a local .xlsm workbook, ensures it contains a VBA project (converting to macro‑enabled format if necessary), loads an X509Certificate2 from a PFX file, creates a DigitalSignature, signs the workbook's VBA project, and then saves the signed workbook directly to a UNC network share using a FileStream.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source workbook (must be macro‑enabled for VBA signing)
            string sourceWorkbookPath = "input.xlsm";

            // Path to the digital certificate (PFX) and its password
            string certificatePath = "mycert.pfx";
            string certificatePassword = "password";

            // UNC network location where the signed workbook will be stored
            string networkFilePath = @"\\fileserver\shared\SignedWorkbook.xlsm";

            try
            {
                // Load the workbook from the local file system
                Workbook workbook = new Workbook(sourceWorkbookPath);

                // Ensure the workbook contains a VBA project; if not, convert it to a macro‑enabled workbook
                if (workbook.VbaProject == null)
                {
                    Console.WriteLine("Workbook does not contain a VBA project. Converting to macro‑enabled format.");
                    string tempPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".xlsm");
                    workbook.Save(tempPath, SaveFormat.Xlsm);
                    workbook = new Workbook(tempPath);
                    File.Delete(tempPath);
                }

                // Load the signing certificate
                X509Certificate2 cert = new X509Certificate2(certificatePath, certificatePassword);

                // Create a digital signature instance
                DigitalSignature digitalSignature = new DigitalSignature(
                    cert,
                    "Signed by Aspose.Cells demo",
                    DateTime.Now
                );

                // Sign the VBA project inside the workbook
                workbook.VbaProject.Sign(digitalSignature);
                Console.WriteLine("VBA project signed successfully.");

                // Save the signed workbook directly to the network location using a stream
                using (FileStream networkStream = new FileStream(networkFilePath, FileMode.Create, FileAccess.Write, FileShare.None))
                {
                    workbook.Save(networkStream, SaveFormat.Xlsm);
                }

                Console.WriteLine($"Signed workbook has been saved to network location: {networkFilePath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
