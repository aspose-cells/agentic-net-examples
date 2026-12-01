// Title: Export a signed VBA project's certificate to a .cer file and verify its existence using Aspose.Cells for .NET (C#)
// Common Searches: C# export signed VBA project certificate to .cer file using Aspose.Cells | Aspose.Cells retrieve VbaProject CertRawData and save as certificate file | verify certificate file creation after exporting VBA project certificate in .NET | check if VBA project is signed before exporting certificate with Aspose.Cells | write certificate raw bytes to file in C# Aspose.Cells example
// Tags: Aspose.Cells VBA certificate export C# | VbaProject CertRawData extraction | save certificate bytes as .cer | file existence check after write C# | signed VBA project detection Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaCertificateExport
{
    // The example loads a macro‑enabled workbook, confirms the VBA project is signed, extracts the raw certificate data via VbaProject.CertRawData, writes the bytes to a .cer file, and then verifies that the certificate file was successfully created, handling missing files and exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook path – change this to the path of a macro‑enabled workbook that contains a signed VBA project.
            string inputWorkbookPath = "SignedWorkbook.xlsm";

            // Output certificate file path.
            string outputCertificatePath = "VbaCertificate.cer";

            try
            {
                // Verify the input workbook exists.
                if (!File.Exists(inputWorkbookPath))
                {
                    Console.WriteLine($"Error: Input workbook not found at \"{Path.GetFullPath(inputWorkbookPath)}\".");
                    return;
                }

                // Load the workbook.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;

                // Check whether the VBA project is signed.
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project in the workbook is not signed. No certificate data to export.");
                    return;
                }

                // Retrieve the raw certificate data.
                byte[] certData = vbaProject.CertRawData;

                if (certData == null || certData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is empty. Unable to export.");
                    return;
                }

                // Write the certificate data to the specified file.
                File.WriteAllBytes(outputCertificatePath, certData);
                Console.WriteLine($"Certificate exported successfully to \"{Path.GetFullPath(outputCertificatePath)}\".");

                // Verify that the file now exists.
                if (File.Exists(outputCertificatePath))
                {
                    Console.WriteLine("Verification succeeded: Certificate file exists.");
                }
                else
                {
                    Console.WriteLine("Verification failed: Certificate file does not exist after write operation.");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors.
                Console.WriteLine("An exception occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
