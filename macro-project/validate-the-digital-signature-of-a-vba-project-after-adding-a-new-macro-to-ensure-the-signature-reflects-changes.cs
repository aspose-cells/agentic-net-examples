// Title: How to validate and re‑sign a VBA project in an XLSM workbook after adding a macro using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells verify VBA project signature after modifying macro | re‑sign VBA project in macro‑enabled workbook with X509Certificate2 using Aspose.Cells | check IsSigned and IsValidSigned flags for VBA project in .xlsm file Aspose.Cells | update digital signature of VBA project after adding new module Aspose.Cells .NET | how to use Aspose.Cells VbaProject.Sign to re‑sign after macro changes
// Tags: Aspose.Cells VBA digital signature handling | VbaProject.Sign method with X509Certificate2 | detect invalid VBA signature after macro edit | macro-enabled workbook signature verification Aspose.Cells | re‑signing VBA project after code changes .NET

using System;
using System.IO;
using System.Text;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

// The example creates a macro‑enabled XLSM workbook, adds an initial VBA module, and signs the VBA project with a PFX certificate via Aspose.Cells. It then loads the workbook to show the IsSigned and IsValidSigned flags, adds a new macro (which invalidates the existing signature), re‑signs the project using a new DigitalSignature, saves the updated file, and finally reloads it to confirm that the signature is valid again.
class Program
{
    static void Main()
    {
        // Paths – adjust these to point to real files on your machine
        string certificatePath = "cert.pfx";          // .pfx file containing a private key
        string certificatePassword = "password";      // password for the .pfx file
        string signedWorkbookPath = "SignedWorkbook.xlsm";
        string updatedWorkbookPath = "SignedWorkbook_Updated.xlsm";

        // Ensure the certificate file exists
        if (!File.Exists(certificatePath))
        {
            Console.WriteLine($"Certificate file not found: {certificatePath}");
            return;
        }

        // -----------------------------------------------------------------
        // STEP 1 – Create a workbook with a VBA project and sign it (if it does not exist)
        // -----------------------------------------------------------------
        if (!File.Exists(signedWorkbookPath))
        {
            Console.WriteLine("Creating initial signed workbook...");

            // Create a new workbook (default is .xlsx, we will save as .xlsm later)
            Workbook wb = new Workbook();

            // Ensure a VBA project exists by adding a dummy module
            VbaProject vbaProject = wb.VbaProject;
            int moduleIdx = vbaProject.Modules.Add(VbaModuleType.Class, "InitialModule");
            VbaModule module = vbaProject.Modules[moduleIdx];
            module.Codes = "Sub InitialMacro()\r\n    MsgBox \"Initial macro\"\r\nEnd Sub";

            // Load the certificate and create a DigitalSignature instance
            X509Certificate2 cert = new X509Certificate2(certificatePath, certificatePassword);
            DigitalSignature signature = new DigitalSignature(cert, "Initial signing of VBA project", DateTime.UtcNow);

            // Sign the VBA project
            vbaProject.Sign(signature);

            // Save as macro‑enabled workbook
            wb.Save(signedWorkbookPath, SaveFormat.Xlsm);
            Console.WriteLine($"Initial signed workbook saved to: {signedWorkbookPath}");
        }

        // -----------------------------------------------------------------
        // STEP 2 – Load the signed workbook and display initial signature status
        // -----------------------------------------------------------------
        Console.WriteLine("\nLoading signed workbook...");
        Workbook workbook = new Workbook(signedWorkbookPath);
        VbaProject vba = workbook.VbaProject;

        Console.WriteLine($"VBA project is signed: {vba.IsSigned}");
        Console.WriteLine($"Signature is valid: {vba.IsValidSigned}");

        // -----------------------------------------------------------------
        // STEP 3 – Add a new macro (or modify an existing one)
        // -----------------------------------------------------------------
        Console.WriteLine("\nAdding a new macro to the VBA project...");

        // Add a new standard module
        int newModuleIdx = vba.Modules.Add(VbaModuleType.Procedural, "NewMacroModule");
        VbaModule newModule = vba.Modules[newModuleIdx];
        newModule.Codes = "Sub NewMacro()\r\n    MsgBox \"This is a newly added macro.\"\r\nEnd Sub";

        // After modification, the existing signature should be invalid
        Console.WriteLine($"After adding macro – IsSigned: {vba.IsSigned}");
        Console.WriteLine($"After adding macro – IsValidSigned: {vba.IsValidSigned}");

        // -----------------------------------------------------------------
        // STEP 4 – Re‑sign the VBA project to reflect the changes
        // -----------------------------------------------------------------
        Console.WriteLine("\nRe‑signing the VBA project to reflect the new macro...");

        X509Certificate2 signingCert = new X509Certificate2(certificatePath, certificatePassword);
        DigitalSignature newSignature = new DigitalSignature(signingCert, "Re‑sign after adding macro", DateTime.UtcNow);
        vba.Sign(newSignature);

        Console.WriteLine($"After re‑signing – IsSigned: {vba.IsSigned}");
        Console.WriteLine($"After re‑signing – IsValidSigned: {vba.IsValidSigned}");

        // Save the updated workbook
        workbook.Save(updatedWorkbookPath, SaveFormat.Xlsm);
        Console.WriteLine($"\nUpdated workbook saved to: {updatedWorkbookPath}");

        // -----------------------------------------------------------------
        // STEP 5 – Load the updated workbook and verify the signature again
        // -----------------------------------------------------------------
        Console.WriteLine("\nVerifying signature of the updated workbook...");
        Workbook verifyWb = new Workbook(updatedWorkbookPath);
        VbaProject verifyVba = verifyWb.VbaProject;

        Console.WriteLine($"Verification – IsSigned: {verifyVba.IsSigned}");
        Console.WriteLine($"Verification – IsValidSigned: {verifyVba.IsValidSigned}");

        // Optionally, display raw certificate data length
        if (verifyVba.IsSigned && verifyVba.CertRawData != null)
        {
            Console.WriteLine($"Certificate raw data length: {verifyVba.CertRawData.Length} bytes");
        }

        Console.WriteLine("\nProcess completed.");
    }
}
