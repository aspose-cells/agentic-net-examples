// Title: How to export a VBA project certificate and verify the exported .cer file size matches the raw certificate data using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export VBA project certificate to .cer and compare file size with CertRawData | verify exported certificate byte length equals raw certificate data in Aspose.Cells workbook | C# code to check if VBA project is signed and validate exported certificate size with Aspose.Cells | how to write VBA certificate bytes to a file and ensure file size matches using Aspose.Cells for .NET | Aspose.Cells load workbook retrieve CertRawData length for certificate size verification
// Tags: Aspose.Cells VBA certificate extraction | VbaProject CertRawData retrieval | C# verify exported .cer file size | certificate byte length validation in .NET | compare raw certificate data size with file size

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsCertificateCheck
{
    // The example loads a workbook with Aspose.Cells, accesses its VbaProject, confirms the project is signed, extracts the raw certificate bytes via CertRawData, writes them to a .cer file, then checks that the exported file size matches the original byte length, reporting success or failure.
    class Program
    {
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            Console.WriteLine("Aspose.Cells VBA Certificate Export and Size Verification");
            Console.WriteLine("------------------------------------------------------");

            if (args.Length == 0)
            {
                Console.WriteLine("Usage: Program.exe <SignedWorkbookPath> [ExportedCertificatePath]");
                return;
            }

            string workbookPath = args[0];
            string exportPath = args.Length > 1 ? args[1] : "ExportedCertificate.cer";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            try
            {
                // Load the workbook; LoadOptions with Auto format works for any supported type
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Auto);
                using (Workbook workbook = new Workbook(workbookPath, loadOptions))
                {
                    VbaProject vbaProject = workbook.VbaProject;

                    if (vbaProject == null)
                    {
                        Console.WriteLine("The workbook does not contain a VBA project.");
                        return;
                    }

                    Console.WriteLine($"VBA Project Name: {vbaProject.Name}");
                    Console.WriteLine($"IsSigned: {vbaProject.IsSigned}");

                    if (!vbaProject.IsSigned)
                    {
                        Console.WriteLine("The VBA project is not signed. No certificate data available.");
                        return;
                    }

                    // Retrieve the raw certificate data
                    byte[] certData = vbaProject.CertRawData;

                    if (certData == null || certData.Length == 0)
                    {
                        Console.WriteLine("Certificate raw data is empty.");
                        return;
                    }

                    Console.WriteLine($"Certificate raw data length (bytes): {certData.Length}");

                    try
                    {
                        // Write the certificate data to the specified file
                        File.WriteAllBytes(exportPath, certData);
                        Console.WriteLine($"Certificate exported to: {Path.GetFullPath(exportPath)}");
                    }
                    catch (Exception writeEx)
                    {
                        Console.WriteLine($"Failed to write certificate file: {writeEx.Message}");
                        return;
                    }

                    // Verify file size matches the expected length
                    FileInfo exportedFileInfo = new FileInfo(exportPath);
                    long fileSize = exportedFileInfo.Length;

                    Console.WriteLine($"Exported file size (bytes): {fileSize}");

                    if (fileSize == certData.Length)
                    {
                        Console.WriteLine("Success: Exported file size matches the certificate raw data length.");
                    }
                    else
                    {
                        Console.WriteLine("Failure: Exported file size does NOT match the certificate raw data length.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
