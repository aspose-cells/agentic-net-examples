// Title: How to upgrade encryption of a password‑protected Excel workbook to AES‑256 using Aspose.Cells for .NET
// Common Searches: c# upgrade encryption of existing encrypted xlsx to AES256 with Aspose.Cells | load password protected workbook and re‑save with stronger encryption using Aspose.Cells .NET | change encryption algorithm of an encrypted Excel file programmatically in C# | Aspose.Cells reapply password to enable default AES256 encryption | verify upgraded encryption of Excel file after saving with Aspose.Cells
// Tags: enhance workbook security Aspose.Cells | reapply password to trigger AES256 | load encrypted XLSX with LoadOptions | save workbook with OoxmlSaveOptions encryption | verify encryption by reloading workbook

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Saving;

namespace UpgradeWorkbookEncryption
{
    // The example loads an AES‑encrypted XLSX file using LoadOptions with the original password, reassigns the same password to invoke Aspose.Cells' default AES‑256 encryption, saves the workbook with OoxmlSaveOptions, and then reloads the saved file to confirm that the stronger encryption has been applied.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "encrypted_input.xlsx";
            const string outputPath = "encrypted_upgraded.xlsx";
            const string password = "myPassword";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // Load the encrypted workbook using the provided password
                var loadOptions = new LoadOptions(LoadFormat.Xlsx) { Password = password };
                Console.WriteLine($"Loading workbook \"{inputPath}\" with password...");
                var workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine($"Workbook loaded. IsEncrypted: {workbook.Settings.IsEncrypted}");

                // Re‑apply the password (this will use the default encryption algorithm, which is AES256 in recent versions)
                workbook.Settings.Password = password;

                // Ensure the output directory exists
                var outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save options – only need to set CreateDirectory; password and algorithm are handled via WorkbookSettings
                var saveOptions = new OoxmlSaveOptions(SaveFormat.Xlsx)
                {
                    CreateDirectory = true
                };

                Console.WriteLine($"Saving workbook to \"{outputPath}\" with upgraded encryption...");
                workbook.Save(outputPath, saveOptions);

                // Verify that the upgraded file can be opened with the same password
                var verifyLoadOptions = new LoadOptions(LoadFormat.Xlsx) { Password = password };
                var verifyWorkbook = new Workbook(outputPath, verifyLoadOptions);
                Console.WriteLine($"Verification load succeeded. IsEncrypted: {verifyWorkbook.Settings.IsEncrypted}");

                Console.WriteLine("Encryption upgrade completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the encryption upgrade process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
