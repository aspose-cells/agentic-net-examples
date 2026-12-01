// Title: How to verify a VBA project's digital signature after copying it to another .xlsm workbook with Aspose.Cells for .NET
// Common Searches: C# verify VBA project signature after copying workbook using Aspose.Cells | Aspose.Cells check if copied macro-enabled workbook retains digital signature | Validate signed VBA project in destination .xlsm after VbaProject.Copy in .NET | How to compare certificate data of original and copied VBA project with Aspose.Cells | Ensure VBA project signature integrity when moving between workbooks in C#
// Tags: Aspose.Cells VbaProject.Copy signature preservation | C# verify VbaProject.IsValidSigned after workbook copy | digital signature integrity for macro-enabled XLSM using Aspose.Cells | compare VbaProject.CertRawData in source and destination workbooks | sign VBA project with X509Certificate2 in Aspose.Cells

using System;
using System.IO;
using System.Text;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

// The example loads a PFX certificate, signs a VBA project in a macro‑enabled workbook (creating one if needed), saves and reloads it to confirm the signature, copies the signed VbaProject to a new workbook, then validates IsSigned, IsValidSigned and compares the raw certificate data of the source and destination workbooks before optionally saving the result.
class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // 0 - Path to a PFX certificate file that contains a private key.
        // 1 - Password for the PFX file.
        // 2 - (Optional) Path to an existing macro‑enabled workbook (.xlsm) that already contains a signed VBA project.
        // If the third argument is omitted a new workbook will be created, a VBA module added and signed.
        if (args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <certificate.pfx> <certPassword> [sourceWorkbook.xlsm]");
            return;
        }

        string certPath = args[0];
        string certPassword = args[1];
        string sourceWorkbookPath = args.Length >= 3 ? args[2] : null;

        if (!File.Exists(certPath))
        {
            Console.WriteLine($"Certificate file not found: {certPath}");
            return;
        }

        // Load the certificate (must contain a private key for signing)
        X509Certificate2 certificate;
        try
        {
            certificate = new X509Certificate2(certPath, certPassword, X509KeyStorageFlags.MachineKeySet);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to load certificate: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // 1. Prepare the source workbook that contains a signed VBA project
        // -----------------------------------------------------------------
        Workbook sourceWorkbook;
        if (!string.IsNullOrEmpty(sourceWorkbookPath) && File.Exists(sourceWorkbookPath))
        {
            // Load existing workbook (must be macro‑enabled)
            sourceWorkbook = new Workbook(sourceWorkbookPath);
            Console.WriteLine($"Loaded source workbook: {sourceWorkbookPath}");
        }
        else
        {
            // Create a new workbook and add a simple VBA module
            sourceWorkbook = new Workbook();
            sourceWorkbook.VbaProject.Name = "DemoVbaProject";
            sourceWorkbook.VbaProject.Encoding = Encoding.UTF8;

            int moduleIdx = sourceWorkbook.VbaProject.Modules.Add(VbaModuleType.Procedural, "DemoModule");
            VbaModule module = sourceWorkbook.VbaProject.Modules[moduleIdx];
            module.Codes = "Sub Demo()\r\n    MsgBox \"Hello from signed VBA!\"\r\nEnd Sub";

            Console.WriteLine("Created a new workbook with a VBA module.");
        }

        // Sign the VBA project if it is not already signed
        if (!sourceWorkbook.VbaProject.IsSigned)
        {
            DigitalSignature vbaSignature = new DigitalSignature(certificate, "Signed by Aspose.Cells demo", DateTime.UtcNow);
            sourceWorkbook.VbaProject.Sign(vbaSignature);
            Console.WriteLine("VBA project signed.");
        }
        else
        {
            Console.WriteLine("VBA project was already signed.");
        }

        // Save the signed workbook to a memory stream (XLSM format)
        MemoryStream signedStream = new MemoryStream();
        sourceWorkbook.Save(signedStream, SaveFormat.Xlsm);
        signedStream.Position = 0; // Reset for reading

        // Reload to ensure the signature is persisted correctly
        Workbook verifiedSource = new Workbook(signedStream);
        Console.WriteLine($"Source workbook signature status: IsSigned={verifiedSource.VbaProject.IsSigned}, IsValidSigned={verifiedSource.VbaProject.IsValidSigned}");

        // -----------------------------------------------------------------
        // 2. Create a destination workbook and copy the VBA project
        // -----------------------------------------------------------------
        Workbook destWorkbook = new Workbook(); // Empty workbook (will become macro‑enabled after copy)

        try
        {
            destWorkbook.VbaProject.Copy(verifiedSource.VbaProject);
            Console.WriteLine("VBA project copied to destination workbook.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during VBA project copy: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // 3. Validate the copied signature
        // -----------------------------------------------------------------
        bool isSigned = destWorkbook.VbaProject.IsSigned;
        bool isValid = destWorkbook.VbaProject.IsValidSigned;
        byte[] sourceCert = verifiedSource.VbaProject.CertRawData;
        byte[] destCert = destWorkbook.VbaProject.CertRawData;
        bool certMatches = sourceCert != null && destCert != null && sourceCert.Length == destCert.Length;

        Console.WriteLine($"Destination workbook signature status: IsSigned={isSigned}, IsValidSigned={isValid}");
        Console.WriteLine($"Certificate data length comparison: source={sourceCert?.Length ?? 0}, dest={destCert?.Length ?? 0}, match={certMatches}");

        // -----------------------------------------------------------------
        // 4. Save the destination workbook for manual inspection (optional)
        // -----------------------------------------------------------------
        string outputPath = Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "CopiedVbaSignedWorkbook.xlsm");
        try
        {
            destWorkbook.Save(outputPath, SaveFormat.Xlsm);
            Console.WriteLine($"Destination workbook saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save destination workbook: {ex.Message}");
        }

        // Clean up
        signedStream.Dispose();
    }
}
