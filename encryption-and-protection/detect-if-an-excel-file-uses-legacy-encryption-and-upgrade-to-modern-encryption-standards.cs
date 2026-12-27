using System;
using System.IO;
using Aspose.Cells;

namespace ExcelEncryptionUpgrade
{
    class Program
    {
        /// <summary>
        /// Detects encryption in an Excel workbook and upgrades it to modern encryption.
        /// Usage:
        ///   ExcelEncryptionUpgrade.exe <inputFilePath> [currentPassword] [newPassword] [outputFilePath]
        /// If the workbook is not encrypted, the program will simply report that and exit.
        /// If the workbook is encrypted, it will be re‑saved with modern encryption.
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: ExcelEncryptionUpgrade.exe <inputFilePath> [currentPassword] [newPassword] [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            string? currentPassword = args.Length > 1 ? args[1] : null;
            string? newPassword = args.Length > 2 ? args[2] : null;
            string? outputPath = args.Length > 3 ? args[3] : null;

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            // Determine default output path if not supplied
            if (string.IsNullOrWhiteSpace(outputPath))
            {
                string ext = Path.GetExtension(inputPath);
                string nameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                string dir = Path.GetDirectoryName(inputPath) ?? string.Empty;
                outputPath = Path.Combine(dir, $"{nameWithoutExt}_upgraded{ext}");
            }

            try
            {
                // Prepare load options – supply password only if we think the file is encrypted.
                LoadOptions loadOptions = new LoadOptions();
                if (!string.IsNullOrEmpty(currentPassword))
                {
                    loadOptions.Password = currentPassword;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // Check if the workbook is encrypted
                bool isEncrypted = workbook.Settings.IsEncrypted;
                Console.WriteLine($"Workbook encrypted: {isEncrypted}");

                if (!isEncrypted)
                {
                    Console.WriteLine("The workbook is not encrypted. No upgrade necessary.");
                    return;
                }

                // Prepare new password – if none supplied, reuse the current one or use a default.
                if (string.IsNullOrEmpty(newPassword))
                {
                    newPassword = currentPassword ?? "StrongPassword123!";
                    Console.WriteLine($"No new password supplied. Using password: {newPassword}");
                }

                // Set the new password on the workbook (modern encryption is used by default)
                workbook.Settings.Password = newPassword;

                // Save with default OoxmlSaveOptions (no explicit password property)
                OoxmlSaveOptions saveOptions = new OoxmlSaveOptions();
                workbook.Save(outputPath, saveOptions);

                Console.WriteLine($"Workbook upgraded and saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine("StackTrace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}