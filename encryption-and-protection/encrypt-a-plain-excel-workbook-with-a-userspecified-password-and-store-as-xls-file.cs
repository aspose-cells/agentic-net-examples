// Title: Encrypt an Excel workbook with a user‑specified password and save it as an XLS file using Aspose.Cells for .NET
// Common Searches: how to set a password on an Excel file and export it as .xls with Aspose.Cells in C# | C# code to apply AES‑128 encryption to a workbook before saving as XLS using Aspose.Cells | Aspose.Cells .NET encrypt workbook and protect document properties when saving to XLS | command line utility to password‑protect Excel files and convert to XLS format with Aspose.Cells | using Workbook.Settings.Password and SetEncryptionOptions to secure XLS output in C#
// Tags: Workbook.Settings.Password Aspose.Cells | SetEncryptionOptions AES128 Aspose.Cells | XlsSaveOptions encrypt document properties | command‑line Excel encryption Aspose.Cells | save encrypted workbook as XLS .NET

using System;
using System.IO;
using Aspose.Cells;

namespace EncryptExcelToXls
{
    // A C# console program that validates input, loads any Excel workbook with Aspose.Cells, applies a user‑provided opening password via Workbook.Settings.Password, enforces AES‑128 encryption with SetEncryptionOptions, configures XlsSaveOptions to encrypt document properties, and saves the protected workbook as an XLS file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: EncryptExcelToXls.exe <inputFilePath> <outputFilePath> <password>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];
            string password = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the source workbook (any supported format)
                Workbook workbook = new Workbook(inputPath);

                // Set the password that will be required to open the file
                workbook.Settings.Password = password;

                // Optional: set stronger encryption (AES 128-bit)
                workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

                // Prepare XLS save options
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    // Encrypt document properties is true by default; set explicitly for clarity
                    EncryptDocumentProperties = true
                };

                // Save as XLS with encryption
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook encrypted successfully and saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during encryption or saving:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
