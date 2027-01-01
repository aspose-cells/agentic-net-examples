using System;
using System.IO;
using System.Security.Cryptography.X509Certificates;
using Aspose.Cells;
using Aspose.Cells.Vba;
using Aspose.Cells.DigitalSignatures;

namespace AsposeCellsCertificateValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust these to point to real files on your machine
            string certificatePath = "certificate.pfx";          // Existing certificate with private key
            string certificatePassword = "password";            // Password for the .pfx file
            string signedWorkbookPath = "SignedWorkbook.xlsm";  // Workbook that will be signed
            string exportedCertPath = "ExportedCert.cer";       // File where CertRawData will be saved

            // Verify that the certificate file exists
            if (!File.Exists(certificatePath))
            {
                Console.WriteLine($"Certificate file not found: {certificatePath}");
                return;
            }

            // -----------------------------------------------------------------
            // 1. Create a simple workbook and sign its VBA project
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";
            sheet.Cells["A1"].PutValue("Signed VBA Project Demo");

            // Add a dummy VBA module so that a VBA project exists
            VbaProject vbaProject = workbook.VbaProject;
            int moduleIndex = vbaProject.Modules.Add(VbaModuleType.Class, "DemoModule");
            VbaModule module = vbaProject.Modules[moduleIndex];
            module.Codes = "Sub Hello()\n    MsgBox \"Hello from VBA!\"\nEnd Sub";

            // Load the certificate and create a DigitalSignature object
            X509Certificate2 cert;
            try
            {
                cert = new X509Certificate2(certificatePath, certificatePassword);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load certificate: {ex.Message}");
                return;
            }

            DigitalSignature digitalSignature = new DigitalSignature(cert, "Signed by Aspose.Cells demo", DateTime.UtcNow);

            // Sign the VBA project
            try
            {
                vbaProject.Sign(digitalSignature);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error signing VBA project: {ex.Message}");
                return;
            }

            // Save the signed workbook
            try
            {
                workbook.Save(signedWorkbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Signed workbook saved to: {signedWorkbookPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save signed workbook: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 2. Load the signed workbook and extract the certificate raw data
            // -----------------------------------------------------------------
            if (!File.Exists(signedWorkbookPath))
            {
                Console.WriteLine($"Signed workbook not found: {signedWorkbookPath}");
                return;
            }

            Workbook loadedWorkbook;
            try
            {
                loadedWorkbook = new Workbook(signedWorkbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load signed workbook: {ex.Message}");
                return;
            }

            VbaProject loadedVbaProject = loadedWorkbook.VbaProject;
            if (!loadedVbaProject.IsSigned)
            {
                Console.WriteLine("The loaded workbook's VBA project is not signed.");
                return;
            }

            byte[] certRawData = loadedVbaProject.CertRawData;
            if (certRawData == null || certRawData.Length == 0)
            {
                Console.WriteLine("Certificate raw data is empty.");
                return;
            }

            // Export the raw data to a .cer file
            try
            {
                File.WriteAllBytes(exportedCertPath, certRawData);
                Console.WriteLine($"Certificate raw data exported to: {exportedCertPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write exported certificate file: {ex.Message}");
                return;
            }

            // -----------------------------------------------------------------
            // 3. Validate that the exported file size matches the raw data length
            // -----------------------------------------------------------------
            if (!File.Exists(exportedCertPath))
            {
                Console.WriteLine($"Exported certificate file not found: {exportedCertPath}");
                return;
            }

            long fileSize = new FileInfo(exportedCertPath).Length;
            long rawDataLength = certRawData.Length;

            Console.WriteLine($"Exported certificate file size: {fileSize} bytes");
            Console.WriteLine($"Certificate raw data length   : {rawDataLength} bytes");

            if (fileSize == rawDataLength)
            {
                Console.WriteLine("Validation SUCCESS: Exported certificate size matches the original raw data length.");
            }
            else
            {
                Console.WriteLine("Validation FAILURE: Size mismatch between exported certificate and raw data.");
            }
        }
    }
}