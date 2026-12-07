// Title: Export a signed VBA project's digital certificate to a PEM file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export VBA project certificate to PEM file | How to backup a signed macro certificate from an Excel workbook with Aspose.Cells | Convert VBA project DER certificate to PEM using .NET | Retrieve VbaProject CertRawData and save as .pem in C# | Check if Excel VBA project is signed and export its certificate with Aspose.Cells
// Tags: Aspose.Cells VBA certificate export | C# DER to PEM conversion utility | VbaProject signed check and retrieval | backup signed macro certificate .NET | Excel VBA project certificate extraction

using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Vba;
using System.Security.Cryptography.X509Certificates;

// The sample program loads an Excel workbook with Aspose.Cells, accesses its VbaProject, verifies the project is signed, extracts the raw DER‑encoded certificate via CertRawData, optionally displays certificate details using X509Certificate2, converts the DER data to PEM format, and writes the PEM string to a user‑specified file for backup.
class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        if (args.Length < 1)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> [outputPemPath]");
            return;
        }

        string inputPath = args[0];
        string outputPath = args.Length >= 2 ? args[1] : Path.ChangeExtension(inputPath, ".pem");

        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
            return;
        }

        try
        {
            // Load the workbook (supports .xlsm, .xlsb, .xlsx with macros, etc.)
            Workbook workbook = new Workbook(inputPath);

            // Access the VBA project
            VbaProject vbaProject = workbook.VbaProject;

            // Check if the VBA project is signed
            if (!vbaProject.IsSigned)
            {
                Console.WriteLine("The VBA project in the workbook is not signed. No certificate to export.");
                return;
            }

            // Retrieve the raw certificate data (DER encoded)
            byte[] certRaw = vbaProject.CertRawData;
            if (certRaw == null || certRaw.Length == 0)
            {
                Console.WriteLine("Certificate raw data is empty.");
                return;
            }

            // Option 1: Use X509Certificate2 to validate the data (optional)
            X509Certificate2 cert = new X509Certificate2(certRaw);
            Console.WriteLine($"Certificate Subject: {cert.Subject}");
            Console.WriteLine($"Certificate Issuer : {cert.Issuer}");
            Console.WriteLine($"Valid From: {cert.NotBefore}, Valid To: {cert.NotAfter}");

            // Convert DER to PEM format
            string pem = ConvertDerToPem(certRaw, "CERTIFICATE");

            // Write PEM to file
            File.WriteAllText(outputPath, pem, Encoding.ASCII);
            Console.WriteLine($"Certificate exported successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    /// <param name="derData">DER encoded data.</param>
    /// <param name="label">PEM label, e.g., "CERTIFICATE".</param>
    /// <returns>PEM formatted string.</returns>
    private static string ConvertDerToPem(byte[] derData, string label)
    {
        const int lineLength = 64;
        string base64 = Convert.ToBase64String(derData);
        StringBuilder sb = new StringBuilder();

        sb.AppendLine($"-----BEGIN {label}-----");
        for (int i = 0; i < base64.Length; i += lineLength)
        {
            int chunkSize = Math.Min(lineLength, base64.Length - i);
            sb.AppendLine(base64.Substring(i, chunkSize));
        }
        sb.AppendLine($"-----END {label}-----");

        return sb.ToString();
    }
}
