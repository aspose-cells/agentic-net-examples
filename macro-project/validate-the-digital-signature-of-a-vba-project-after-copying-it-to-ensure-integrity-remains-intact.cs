// Title: Validate the digital signature of a copied VBA project in an XLSM workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# verify VBA project signature after copying to another XLSM file | how to check IsValidSigned property of a VBA project in a copied workbook with Aspose.Cells | C# code to validate digital signature of a VBA macro after workbook copy using Aspose.Cells | compare original certificate with copied VBA project's certificate raw data Aspose.Cells | ensure VBA project signature integrity when moving between macro‑enabled Excel files in .NET
// Tags: Aspose.Cells VBA project signature verification C# | copy VBA project between XLSM workbooks Aspose.Cells | VbaProject.IsSigned property usage | VbaProject.IsValidSigned validation | digital signature integrity after workbook copy | VBA project certificate matching Aspose.Cells

using System;
using System.IO;
using System.Text;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

// The example creates or loads a macro‑enabled workbook, signs its VBA project with a .pfx certificate, saves it, copies the signed VBA project to a new XLSM workbook, and then reloads the destination file to verify the VbaProject.IsSigned and VbaProject.IsValidSigned properties. It also demonstrates how to compare the copied project's certificate raw data with the original certificate to confirm that the digital signature remains intact after the copy operation.
class Program
{
    static void Main()
    {
        // Paths – adjust as needed
        string certificatePath = "cert.pfx";
        string certificatePassword = "password";
        string sourceWorkbookPath = "SourceSigned.xlsm";
        string destinationWorkbookPath = "DestCopied.xlsm";

        // Ensure the certificate file exists
        if (!File.Exists(certificatePath))
        {
            Console.WriteLine($"Certificate file not found: {certificatePath}");
            Console.WriteLine("Place a valid .pfx certificate at the specified location and rerun the program.");
            return;
        }

        // -----------------------------------------------------------------
        // Step 1: Create (or load) a source workbook that contains a VBA project
        // and sign it with the provided certificate.
        // -----------------------------------------------------------------
        Workbook sourceWorkbook;
        if (File.Exists(sourceWorkbookPath))
        {
            sourceWorkbook = new Workbook(sourceWorkbookPath);
            Console.WriteLine($"Loaded existing workbook: {sourceWorkbookPath}");
        }
        else
        {
            sourceWorkbook = new Workbook();
            // Ensure the workbook is macro‑enabled by saving as .xlsm later
            // Add a simple VBA module so the project is not empty
            VbaProject srcVba = sourceWorkbook.VbaProject;
            int modIdx = srcVba.Modules.Add(VbaModuleType.Procedural, "DemoModule");
            VbaModule module = srcVba.Modules[modIdx];
            module.Codes = "Sub Demo()\r\n    MsgBox \"Hello from VBA!\"\r\nEnd Sub";
            Console.WriteLine("Created new workbook with a VBA module.");
        }

        // Sign the VBA project if it is not already signed
        VbaProject sourceVbaProject = sourceWorkbook.VbaProject;
        if (!sourceVbaProject.IsSigned)
        {
            try
            {
                X509Certificate2 cert = new X509Certificate2(certificatePath, certificatePassword);
                DigitalSignature signature = new DigitalSignature(cert, "Signed by Aspose.Cells demo", DateTime.UtcNow);
                sourceVbaProject.Sign(signature);
                Console.WriteLine("VBA project signed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error signing VBA project: {ex.Message}");
                return;
            }
        }
        else
        {
            Console.WriteLine("Source VBA project is already signed.");
        }

        // Save the signed source workbook (if it was newly created)
        sourceWorkbook.Save(sourceWorkbookPath, SaveFormat.Xlsm);
        Console.WriteLine($"Source workbook saved to: {sourceWorkbookPath}");

        // -----------------------------------------------------------------
        // Step 2: Load the signed source workbook and copy its VBA project
        // to a new destination workbook.
        // -----------------------------------------------------------------
        Workbook destWorkbook = new Workbook(); // empty workbook
        try
        {
            // Reload source to ensure we work with the persisted file
            Workbook loadedSource = new Workbook(sourceWorkbookPath);
            VbaProject loadedSourceVba = loadedSource.VbaProject;

            VbaProject destVba = destWorkbook.VbaProject;
            destVba.Copy(loadedSourceVba);
            Console.WriteLine("VBA project copied to destination workbook.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during VBA project copy: {ex.Message}");
            return;
        }

        // Save the destination workbook
        destWorkbook.Save(destinationWorkbookPath, SaveFormat.Xlsm);
        Console.WriteLine($"Destination workbook saved to: {destinationWorkbookPath}");

        // -----------------------------------------------------------------
        // Step 3: Validate the digital signature of the copied VBA project.
        // -----------------------------------------------------------------
        try
        {
            Workbook verifyWorkbook = new Workbook(destinationWorkbookPath);
            VbaProject copiedVba = verifyWorkbook.VbaProject;

            Console.WriteLine("\n--- Validation Results ---");
            Console.WriteLine($"IsSigned: {copiedVba.IsSigned}");
            Console.WriteLine($"IsValidSigned: {copiedVba.IsValidSigned}");

            if (copiedVba.IsSigned)
            {
                byte[] certData = copiedVba.CertRawData;
                Console.WriteLine($"Certificate raw data length: {certData?.Length ?? 0}");

                // Optional: compare with original certificate raw data
                X509Certificate2 originalCert = new X509Certificate2(certificatePath, certificatePassword);
                byte[] originalRaw = originalCert.RawData;
                bool sameCertificate = originalRaw.Length == certData?.Length &&
                                        originalRaw.AsSpan().SequenceEqual(certData);
                Console.WriteLine($"Certificate matches original: {sameCertificate}");
            }
            else
            {
                Console.WriteLine("The copied VBA project is not signed.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during signature validation: {ex.Message}");
        }
    }
}
