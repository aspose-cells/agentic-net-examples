// Title: Export a signed VBA project certificate to a temporary .cer file and load it into X509Certificate2 with Aspose.Cells for .NET
// Common Searches: how to extract a VBA project certificate from an .xlsm workbook using Aspose.Cells C# | C# code to export VBA signature certificate to a temporary file with Aspose.Cells | load X509Certificate2 from VBA certificate bytes after extracting with Aspose.Cells | check if VBA project is signed and read its certificate details in .NET
// Tags: export VBA project certificate to .cer using Aspose.Cells | load X509Certificate2 from VBA certificate byte array | inspect signed VBA project certificate in C# | temporary file cleanup after certificate export | Aspose.Cells VbaProject IsSigned verification

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;
using System.Security.Cryptography.X509Certificates;

namespace AsposeCellsVbaCertificateExport
{
    // The example loads an Excel workbook, accesses its VBA project, verifies the project is signed, extracts the raw certificate data, writes it to a temporary .cer file, creates an X509Certificate2 object from the data, displays key certificate properties, and finally deletes the temporary file.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file that contains a signed VBA project.
            // You can pass the path as a command‑line argument or modify the string below.
            string workbookPath = args.Length > 0 ? args[0] : "SignedWorkbook.xlsm";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;

                // Verify that the VBA project is signed.
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project in the workbook is not signed. No certificate data available.");
                    return;
                }

                // Retrieve the raw certificate data.
                byte[] certRawData = vbaProject.CertRawData;

                if (certRawData == null || certRawData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is empty.");
                    return;
                }

                // Export the certificate to a temporary file.
                string tempCertPath = Path.Combine(Path.GetTempPath(), Guid.NewGuid().ToString() + ".cer");
                File.WriteAllBytes(tempCertPath, certRawData);
                Console.WriteLine($"Certificate exported to temporary file: {tempCertPath}");

                // Load the certificate into an X509Certificate2 object.
                X509Certificate2 certificate = new X509Certificate2(certRawData);

                // Display certificate information.
                Console.WriteLine("=== Certificate Information ===");
                Console.WriteLine($"Subject        : {certificate.Subject}");
                Console.WriteLine($"Issuer         : {certificate.Issuer}");
                Console.WriteLine($"Thumbprint     : {certificate.Thumbprint}");
                Console.WriteLine($"Not Before     : {certificate.NotBefore}");
                Console.WriteLine($"Not After      : {certificate.NotAfter}");
                Console.WriteLine($"Serial Number  : {certificate.SerialNumber}");
                Console.WriteLine($"Signature Algo : {certificate.SignatureAlgorithm.FriendlyName}");
                Console.WriteLine($"Public Key Algo: {certificate.PublicKey.Oid.FriendlyName}");
                Console.WriteLine("=== End of Certificate ===");

                // Clean up the temporary file.
                try
                {
                    File.Delete(tempCertPath);
                    Console.WriteLine("Temporary certificate file deleted.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Unable to delete temporary file. {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
