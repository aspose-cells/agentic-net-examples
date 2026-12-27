using System;
using System.IO;
using System.Linq;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

class Program
{
    static void Main(string[] args)
    {
        // Expected arguments:
        // args[0] - Thumbprint of the certificate in the Windows certificate store (CurrentUser\My)
        // args[1] - (Optional) Output file path for the signed workbook. If omitted, a file named SignedVbaProject.xlsm will be created on the desktop.
        if (args.Length == 0 || string.IsNullOrWhiteSpace(args[0]))
        {
            Console.WriteLine("Usage: Program <certificate_thumbprint> [output_path]");
            return;
        }

        string thumbprint = args[0].Replace(" ", string.Empty).ToUpperInvariant();
        string outputPath = args.Length > 1
            ? args[1]
            : Path.Combine(Environment.GetFolderPath(Environment.SpecialFolder.Desktop), "SignedVbaProject.xlsm");

        try
        {
            // ------------------------------------------------------------
            // 1. Retrieve the certificate from the CurrentUser\My store
            // ------------------------------------------------------------
            X509Store store = new X509Store(StoreName.My, StoreLocation.CurrentUser);
            store.Open(OpenFlags.ReadOnly);
            X509Certificate2 certificate = store.Certificates
                .Find(X509FindType.FindByThumbprint, thumbprint, false)
                .OfType<X509Certificate2>()
                .FirstOrDefault();
            store.Close();

            if (certificate == null)
            {
                Console.WriteLine($"Certificate with thumbprint '{thumbprint}' was not found in the CurrentUser\\My store.");
                return;
            }

            Console.WriteLine($"Certificate found: Subject = {certificate.Subject}");

            // ------------------------------------------------------------
            // 2. Create a new workbook and add a simple VBA module
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();

            VbaProject vbaProject = workbook.VbaProject;
            if (vbaProject == null)
            {
                Console.WriteLine("Failed to obtain VbaProject from the workbook.");
                return;
            }

            // Add a standard module (use Class type if Standard is unavailable)
            int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "Module1");
            VbaModule vbaModule = vbaProject.Modules[moduleIndex];
            vbaModule.Codes = @"Sub HelloWorld()
    MsgBox ""Hello from signed VBA!""
End Sub";

            Console.WriteLine("VBA module added successfully.");

            // ------------------------------------------------------------
            // 3. Create a DigitalSignature object using the retrieved certificate
            // ------------------------------------------------------------
            DigitalSignature digitalSignature = new DigitalSignature(
                certificate,
                "Signed by Aspose.Cells example",
                DateTime.Now);

            // ------------------------------------------------------------
            // 4. Sign the VBA project
            // ------------------------------------------------------------
            vbaProject.Sign(digitalSignature);
            Console.WriteLine("VBA project signed.");

            // ------------------------------------------------------------
            // 5. Save the workbook as a macro-enabled file (.xlsm)
            // ------------------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsm);
            Console.WriteLine($"Workbook saved to: {outputPath}");

            // ------------------------------------------------------------
            // 6. Verify the signature by reloading the file (ensure file exists)
            // ------------------------------------------------------------
            if (File.Exists(outputPath))
            {
                Workbook verifyWorkbook = new Workbook(outputPath);
                VbaProject verifyVba = verifyWorkbook.VbaProject;

                Console.WriteLine($"IsSigned: {verifyVba.IsSigned}");
                Console.WriteLine($"IsValidSigned: {verifyVba.IsValidSigned}");
            }
            else
            {
                Console.WriteLine($"Verification failed: file not found at {outputPath}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}