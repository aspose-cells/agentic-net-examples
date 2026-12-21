// Title: Export VBA project certificate with try‑catch error handling in C# using Aspose.Cells for unsigned macro‑enabled workbooks
// Common Searches: C# Aspose.Cells export VBA certificate from unsigned .xlsm workbook | how to catch exception when VbaProject CertRawData is null in Aspose.Cells | sample code for exporting VBA project certificate with error handling in Aspose.Cells | retrieve and save VBA project certificate using Aspose.Cells C# try catch | handle InvalidOperationException for unsigned VBA project in Aspose.Cells
// Tags: Aspose.Cells VBA certificate export C# | VbaProject CertRawData null handling | unsigned .xlsm workbook certificate extraction | try-catch error handling Aspose.Cells VBA | save exported certificate as .cer file

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace ExportVbaCertificateDemo
{
    // The example creates or loads an unsigned macro‑enabled workbook, accesses its VbaProject, attempts to read the CertRawData property, throws an InvalidOperationException when no certificate is present, writes the certificate to a .cer file if available, and wraps the entire export process in a try‑catch block that logs any errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that will be used for the demo.
            // If the file does not exist, we create a new macro-enabled workbook (unsigned).
            string workbookPath = "UnsignedVbaProject.xlsm";

            // Ensure the workbook exists.
            if (!File.Exists(workbookPath))
            {
                // Create a new workbook and save it as a macro‑enabled file.
                Workbook newWorkbook = new Workbook();
                // Saving as Xlsm automatically creates an empty VBA project.
                newWorkbook.Save(workbookPath, SaveFormat.Xlsm);
                Console.WriteLine($"Created new unsigned workbook at '{Path.GetFullPath(workbookPath)}'.");
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;

                // Attempt to export the certificate raw data.
                // For an unsigned project, CertRawData will be null.
                byte[] certData = vbaProject.CertRawData;

                if (certData == null || certData.Length == 0)
                {
                    // Simulate an error condition for demonstration purposes.
                    // In real scenarios, you might simply handle the null case.
                    throw new InvalidOperationException("The VBA project is not signed; no certificate data is available.");
                }

                // Define output file for the exported certificate.
                string certOutputPath = "ExportedVbaCertificate.cer";

                // Write the certificate data to a file.
                File.WriteAllBytes(certOutputPath, certData);
                Console.WriteLine($"Certificate exported successfully to '{Path.GetFullPath(certOutputPath)}'.");
            }
            catch (Exception ex)
            {
                // Handle any exceptions that occur during the export process.
                Console.WriteLine("An error occurred while exporting the VBA certificate:");
                Console.WriteLine($"Message: {ex.Message}");
                Console.WriteLine($"StackTrace: {ex.StackTrace}");
            }
        }
    }
}
