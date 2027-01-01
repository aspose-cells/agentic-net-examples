// Title: Export a signed VBA project's digital certificate to a .cer file from a macro‑enabled workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to extract a VBA project's digital certificate from an .xlsm workbook with Aspose.Cells C# | Aspose.Cells C# export signed VBA project CertRawData to .cer file | C# code to save VBA macro project certificate bytes using Aspose.Cells | retrieve and write VBA project certificate from a macro‑enabled Excel file in .NET | export VBA certificate from workbook using Aspose.Cells VbaProject API
// Tags: Aspose.Cells VbaProject certificate extraction | C# write CertRawData to .cer file | macro-enabled Excel workbook signed VBA handling | retrieve VBA digital certificate bytes .NET | export signed VBA project certificate using Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

namespace ExportVbaCertificate
{
    // The console app validates input and output paths, loads a macro‑enabled workbook with Aspose.Cells, accesses its VbaProject, checks that the project is signed, extracts the raw certificate data via CertRawData, creates the destination directory if needed, and writes the certificate bytes to a .cer file, reporting success or errors.
    class Program
    {
        /// <param name="args">
        /// args[0] - Full path to the source workbook (must be a macro‑enabled file such as .xlsm or .xlsb).
        /// args[1] - Full path where the certificate file (.cer) will be saved.
        /// </param>
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args == null || args.Length != 2)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: ExportVbaCertificate.exe <inputWorkbookPath> <outputCertificatePath>");
                return;
            }

            string workbookPath = args[0];
            string certOutputPath = args[1];

            // Verify that the input workbook exists
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook (auto‑detect format)
                Workbook workbook = new Workbook(workbookPath);

                // Access the VBA project
                VbaProject vbaProject = workbook.VbaProject;

                // Check if the VBA project is signed
                if (!vbaProject.IsSigned)
                {
                    Console.WriteLine("The VBA project in the workbook is not signed. No certificate data available.");
                    return;
                }

                // Retrieve the raw certificate data
                byte[] certData = vbaProject.CertRawData;

                if (certData == null || certData.Length == 0)
                {
                    Console.WriteLine("Certificate data is empty. Nothing to export.");
                    return;
                }

                // Ensure the directory for the output file exists
                string outputDir = Path.GetDirectoryName(certOutputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Write the certificate bytes to the specified file
                File.WriteAllBytes(certOutputPath, certData);
                Console.WriteLine($"Certificate exported successfully to \"{certOutputPath}\" (size: {certData.Length} bytes).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while exporting the certificate:");
                Console.WriteLine(ex.Message);
                // Optionally, for debugging, uncomment the following line:
                // Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
