// Title: Export a signed VBA project's digital certificate to a .cer file using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells export VBA project certificate to file | save signed VBA macro certificate as .cer with Aspose.Cells | extract CertRawData from VbaProject using Aspose.Cells C# | backup VBA project digital certificate from Excel workbook Aspose.Cells | write VBA project certificate to MemoryStream Aspose.Cells example
// Tags: Aspose.Cells VBA certificate export | VbaProject CertRawData retrieval | signed VBA project .cer backup | C# MemoryStream certificate write | macro-enabled workbook certificate extraction

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace ExportVbaCertificate
{
    // The example validates input, loads a macro-enabled workbook with Aspose.Cells, accesses its VbaProject, verifies the project is signed, retrieves the raw certificate data via CertRawData, writes the certificate to a .cer file, and demonstrates exporting the same data through a MemoryStream for additional backup scenarios.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args == null || args.Length == 0)
            {
                Console.WriteLine("Error: No input workbook path provided.");
                Console.WriteLine("Usage: ExportVbaCertificate.exe <inputWorkbookPath> [outputCertificatePath]");
                return;
            }

            string workbookPath = args[0];
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            // Determine output path
            string outputPath;
            if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
            {
                outputPath = args[1];
            }
            else
            {
                // Default to same folder with .cer extension
                string directory = Path.GetDirectoryName(workbookPath);
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(workbookPath);
                outputPath = Path.Combine(directory, $"{fileNameWithoutExt}_VbaCertificate.cer");
            }

            try
            {
                // Load the workbook (supports macro-enabled formats such as .xlsm, .xlsb)
                Workbook workbook = new Workbook(workbookPath);
                VbaProject vbaProject = workbook.VbaProject;

                if (vbaProject == null)
                {
                    Console.WriteLine("The workbook does not contain a VBA project.");
                    return;
                }

                // Check if the VBA project is signed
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

                // Write the certificate to a file directly
                File.WriteAllBytes(outputPath, certData);
                Console.WriteLine($"Certificate exported successfully to \"{outputPath}\" (size: {certData.Length} bytes).");

                // Additionally demonstrate exporting via a MemoryStream (optional)
                using (MemoryStream ms = new MemoryStream())
                {
                    ms.Write(certData, 0, certData.Length);
                    ms.Position = 0; // Reset position for any further processing if needed

                    // Example: copy the stream to another file (same content)
                    string streamCopyPath = Path.Combine(Path.GetDirectoryName(outputPath) ?? "", "CopyFromStream.cer");
                    using (FileStream fs = new FileStream(streamCopyPath, FileMode.Create, FileAccess.Write))
                    {
                        ms.CopyTo(fs);
                    }
                    Console.WriteLine($"Certificate also saved from MemoryStream to \"{streamCopyPath}\".");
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
