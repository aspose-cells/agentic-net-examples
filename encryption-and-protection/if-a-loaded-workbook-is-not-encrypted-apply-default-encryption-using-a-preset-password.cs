// Title: Encrypt an unprotected Excel workbook with a preset password using Aspose.Cells for .NET
// Common Searches: C# code to add password protection to an Excel file only if it is not already encrypted with Aspose.Cells | how to check workbook.IsEncrypted and assign workbook.Settings.Password in Aspose.Cells | apply default encryption to a loaded workbook and save as .xlsx using Aspose.Cells .NET | programmatically encrypt Excel workbook with a fixed password using Aspose.Cells library | detect unencrypted workbook and save encrypted copy using Aspose.Cells in C#
// Tags: Aspose.Cells workbook encryption C# | programmatic Excel password protection | Workbook.Settings.Password usage | detect unencrypted workbook Aspose.Cells | save encrypted Excel as Xlsx with Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionDemo
{
    // The example loads an Excel workbook with Aspose.Cells, checks Settings.IsEncrypted, and if the file is not encrypted it sets a preset password via Settings.Password and saves the workbook as an encrypted XLSX; otherwise the original file remains unchanged.
    class Program
    {
        // Preset password to apply when the workbook is not encrypted
        private const string PresetPassword = "MySecretPassword123";

        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: WorkbookEncryptionDemo <inputWorkbookPath> [outputWorkbookPath]");
                return;
            }

            string inputPath = args[0];
            string outputPath = args.Length >= 2 ? args[1] : GetEncryptedOutputPath(inputPath);

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook without any password (untrusted source)
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook \"{Path.GetFileName(inputPath)}\" successfully.");

                // Check if the workbook is already encrypted
                bool isEncrypted = workbook.Settings.IsEncrypted;
                Console.WriteLine($"IsEncrypted: {isEncrypted}");

                if (!isEncrypted)
                {
                    // Apply default encryption using the preset password
                    workbook.Settings.Password = PresetPassword;
                    Console.WriteLine($"Workbook is not encrypted. Applying encryption with preset password.");

                    // Optionally, you can also set IsDefaultEncrypted to true if you want Excel‑like default behavior
                    // workbook.Settings.IsDefaultEncrypted = true;

                    // Save the encrypted workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Encrypted workbook saved to \"{outputPath}\".");
                }
                else
                {
                    Console.WriteLine("Workbook is already encrypted. No changes applied.");
                }

                // Clean up
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine($"StackTrace: {ex.StackTrace}");
            }
        }

        private static string GetEncryptedOutputPath(string originalPath)
        {
            string directory = Path.GetDirectoryName(originalPath) ?? "";
            string fileNameWithoutExt = Path.GetFileNameWithoutExtension(originalPath);
            string extension = Path.GetExtension(originalPath);
            string newFileName = $"{fileNameWithoutExt}.encrypted{extension}";
            return Path.Combine(directory, newFileName);
        }
    }
}
