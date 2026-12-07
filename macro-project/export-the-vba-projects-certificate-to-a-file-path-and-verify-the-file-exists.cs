// Title: Export a signed VBA project's certificate to a file and verify its creation with Aspose.Cells for .NET (C#)
// Common Searches: how to extract a VBA project certificate from an .xlsm workbook using Aspose.Cells C# | Aspose.Cells C# export signed VBA certificate to a .cer file | verify that the exported VBA certificate file exists after using Aspose.Cells | C# code to get CertRawData from VbaProject and save it to disk | save VBA project signing certificate from a macro-enabled Excel file with Aspose.Cells
// Tags: Aspose.Cells VbaProject certificate extraction | write certificate raw data to file C# | verify exported certificate file presence | handle signed VBA projects in .xlsm workbooks | retrieve CertRawData from macro-enabled workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Vba;

// The example loads a macro-enabled workbook using Aspose.Cells, accesses its VbaProject, checks that the project is signed, extracts the raw certificate bytes via CertRawData, writes those bytes to a specified .cer file (creating the target directory if needed), and then confirms the export succeeded by verifying the file's existence and reporting its size.
class Program
{
    /// <param name="args">
    /// args[0] - Path to the input workbook (must be a macro-enabled file, e.g., .xlsm)  
    /// args[1] - Destination file path for the exported certificate (e.g., C:\Temp\VbaCert.cer)
    /// </param>
    static void Main(string[] args)
    {
        if (args == null || args.Length < 2)
        {
            Console.WriteLine("Usage: Program.exe <inputWorkbookPath> <outputCertificatePath>");
            return;
        }

        string workbookPath = args[0];
        string certOutputPath = args[1];

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: Input workbook not found at '{workbookPath}'.");
            return;
        }

        try
        {
            // Load the workbook (auto-detect format)
            Workbook workbook = new Workbook(workbookPath);

            // Access the VBA project
            VbaProject vbaProject = workbook.VbaProject;

            // Verify that the VBA project exists and is signed
            if (vbaProject == null)
            {
                Console.WriteLine("The workbook does not contain a VBA project.");
                return;
            }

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

            // Ensure the directory for the output file exists
            string certDir = Path.GetDirectoryName(certOutputPath);
            if (!string.IsNullOrEmpty(certDir) && !Directory.Exists(certDir))
            {
                Directory.CreateDirectory(certDir);
            }

            // Write the certificate to the specified file
            File.WriteAllBytes(certOutputPath, certData);
            Console.WriteLine($"Certificate exported to: {certOutputPath}");

            // Verify that the file now exists
            if (File.Exists(certOutputPath))
            {
                FileInfo info = new FileInfo(certOutputPath);
                Console.WriteLine($"Verification succeeded. File size: {info.Length} bytes.");
            }
            else
            {
                Console.WriteLine("Verification failed: Certificate file was not created.");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An exception occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
