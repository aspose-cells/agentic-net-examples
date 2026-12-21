// Title: Export a signed VBA project's certificate to a .cer file with Aspose.Cells for .NET (C#)
// Common Searches: how to extract a VBA signing certificate from a signed .xlsm workbook using Aspose.Cells in C# | Aspose.Cells C# export VbaProject CertRawData to .cer file | save VBA project certificate bytes to file with Aspose.Cells .NET API | retrieve and write signed macro workbook certificate using Aspose.Cells VbaProject | C# code to export VBA project certificate from macro-enabled Excel file
// Tags: Aspose.Cells export VBA signing certificate | VbaProject CertRawData retrieval | write certificate bytes to .cer using C# | signed macro workbook certificate extraction | check VBA project IsSigned with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsCertificateExport
{
    // Loads a macro-enabled workbook, verifies the VBA project is signed, extracts the raw certificate data via VbaProject.CertRawData, and writes the byte array to a .cer file for external distribution.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input workbook path
            string workbookPath = args.Length > 0 ? args[0] : "SignedWorkbook.xlsm";

            // Determine output certificate file path
            string outputCertPath = args.Length > 1 ? args[1] : "VbaCertificate.cer";

            // Validate workbook existence
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at \"{workbookPath}\".");
                return;
            }

            try
            {
                // Load the workbook (supports macro-enabled formats such as .xlsm, .xlsb)
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project associated with the workbook
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check whether the VBA project is signed
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project is not signed. No certificate data is available.");
                    return;
                }

                // Retrieve the raw certificate data
                byte[] certRawData = vbaProject.CertRawData;

                if (certRawData == null || certRawData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is empty.");
                    return;
                }

                // Write the certificate bytes to the specified file
                File.WriteAllBytes(outputCertPath, certRawData);

                Console.WriteLine($"Certificate successfully exported to \"{Path.GetFullPath(outputCertPath)}\".");
                Console.WriteLine($"Certificate size: {certRawData.Length} bytes.");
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
