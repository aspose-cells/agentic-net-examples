// Title: How to export a signed VBA project's digital certificate to a MemoryStream using Aspose.Cells for .NET
// Common Searches: C# extract VBA project certificate from a signed .xlsm workbook with Aspose.Cells | save VBA digital certificate to a MemoryStream in Aspose.Cells .NET | retrieve CertRawData from VbaProject and write it to a .cer file in C# | check VbaProject.IsSigned before exporting the certificate using Aspose.Cells | convert VBA project certificate bytes to a MemoryStream for further processing
// Tags: Aspose.Cells VbaProject certificate extraction | export VBA certificate to MemoryStream C# | retrieve CertRawData from signed VBA project | save VBA certificate as .cer file using Aspose.Cells | validate VbaProject.IsSigned before export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace ExportVbaCertificate
{
    // The example loads an Excel workbook, accesses its VbaProject, verifies the project is signed, extracts the raw certificate bytes via CertRawData, writes those bytes into a MemoryStream, resets the stream position, and optionally saves the stream content as a .cer file next to the workbook.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: full path to the Excel workbook that contains the VBA project.
        /// If omitted, the program will prompt the user to enter a path.
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Determine the workbook file to load.
                // ------------------------------------------------------------
                string workbookPath;
                if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
                {
                    workbookPath = args[0];
                }
                else
                {
                    Console.Write("Enter the full path to the Excel workbook (e.g., C:\\Temp\\SignedWorkbook.xlsm): ");
                    workbookPath = Console.ReadLine()?.Trim();
                }

                if (string.IsNullOrEmpty(workbookPath) || !File.Exists(workbookPath))
                {
                    Console.WriteLine("Error: The specified workbook file does not exist.");
                    return;
                }

                // ------------------------------------------------------------
                // 2. Load the workbook.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(workbookPath);

                // ------------------------------------------------------------
                // 3. Access the VBA project.
                // ------------------------------------------------------------
                VbaProject vbaProject = workbook.VbaProject;
                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // ------------------------------------------------------------
                // 4. Check whether the VBA project is signed.
                // ------------------------------------------------------------
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project is not signed. No certificate data is available.");
                    return;
                }

                // ------------------------------------------------------------
                // 5. Retrieve the raw certificate data.
                // ------------------------------------------------------------
                byte[] certData = vbaProject.CertRawData;
                if (certData == null || certData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is empty.");
                    return;
                }

                // ------------------------------------------------------------
                // 6. Export the certificate to a MemoryStream.
                // ------------------------------------------------------------
                using (MemoryStream certStream = new MemoryStream())
                {
                    certStream.Write(certData, 0, certData.Length);
                    certStream.Position = 0; // Reset position for any downstream consumer.

                    Console.WriteLine($"Certificate exported to MemoryStream. Length: {certStream.Length} bytes.");

                    // ------------------------------------------------------------
                    // Optional demonstration: write the stream to a .cer file.
                    // ------------------------------------------------------------
                    string outputCertPath = Path.Combine(
                        Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                        Path.GetFileNameWithoutExtension(workbookPath) + "_VbaCertificate.cer");

                    using (FileStream fileOut = new FileStream(outputCertPath, FileMode.Create, FileAccess.Write))
                    {
                        certStream.CopyTo(fileOut);
                    }

                    Console.WriteLine($"Certificate also saved to file: {outputCertPath}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
