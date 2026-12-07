// Title: Export a signed VBA project's certificate to a .cer file via MemoryStream using Aspose.Cells for .NET (C#)
// Common Searches: c# export signed VBA project certificate to .cer using Aspose.Cells | how to get CertRawData from a macro-enabled workbook with Aspose.Cells | save VBA project digital signature to disk in .NET | extract certificate of a signed macro from an .xlsm file with C# | write VBA certificate bytes into a MemoryStream then to a file using Aspose.Cells
// Tags: Aspose.Cells VbaProject certificate extraction | C# read VbaProject certificate bytes | MemoryStream write to .cer file .NET | load signed macro-enabled workbook Aspose.Cells | extract VBA digital signature from .xlsm file

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace AsposeCellsVbaCertificateExport
{
    // The example loads a macro‑enabled workbook, checks that its VBA project is signed, obtains the raw certificate bytes via VbaProject.CertRawData, writes those bytes into a MemoryStream, resets the stream position, and finally saves the stream contents as a .cer file on disk.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook that contains a signed VBA project.
            // Adjust this path to point to a real .xlsm file with a signed VBA project.
            const string inputWorkbookPath = "SignedWorkbook.xlsm";

            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: The workbook \"{inputWorkbookPath}\" was not found.");
                Console.WriteLine("Place a macro‑enabled workbook with a signed VBA project at the specified location and rerun the program.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputWorkbookPath);

                // Access the VBA project.
                VbaProject vbaProject = workbook.VbaProject;

                // Verify that the VBA project is signed.
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project in the workbook is not signed. No certificate data is available.");
                    return;
                }

                // Retrieve the raw certificate data.
                byte[] certRawData = vbaProject.CertRawData;

                if (certRawData == null || certRawData.Length == 0)
                {
                    Console.WriteLine("Certificate raw data is empty.");
                    return;
                }

                // Export the certificate to a MemoryStream.
                using (MemoryStream certStream = new MemoryStream())
                {
                    certStream.Write(certRawData, 0, certRawData.Length);
                    certStream.Position = 0; // Reset position for any subsequent reads.

                    // Write the stream contents to a file on disk.
                    const string outputCertificatePath = "ExportedVbaCertificate.cer";
                    File.WriteAllBytes(outputCertificatePath, certStream.ToArray());

                    Console.WriteLine($"Certificate exported successfully to \"{outputCertificatePath}\".");
                    Console.WriteLine($"Certificate size: {certStream.Length} bytes.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
