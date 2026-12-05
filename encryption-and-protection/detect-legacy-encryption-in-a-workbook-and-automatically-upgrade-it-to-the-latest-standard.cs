// Title: Detect and Upgrade Legacy Excel Workbook Encryption to StrongCryptographicProvider with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells detect if an Excel workbook uses legacy encryption | How to upgrade an encrypted Excel file to StrongCryptographicProvider using Aspose.Cells | Aspose.Cells set new encryption options for an already encrypted workbook in .NET | Convert old Excel encryption type to modern strong encryption with Aspose.Cells C# | Programmatically reapply password after changing encryption algorithm in Aspose.Cells | Load encrypted Excel file with password and save with stronger encryption using Aspose.Cells
// Tags: detect legacy encryption Aspose.Cells | upgrade Excel workbook encryption C# | SetEncryptionOptions StrongCryptographicProvider Aspose.Cells | preserve workbook password during encryption upgrade | load encrypted workbook with password Aspose.Cells | save workbook as Xlsx with strong encryption .NET

using System;
using System.IO;
using Aspose.Cells;

namespace LegacyEncryptionUpgrade
{
    // The sample loads an Excel file (optionally using a supplied password) with Aspose.Cells, checks for encryption and its type via reflection, and if a legacy encryption is found it re‑applies the original password, calls SetEncryptionOptions to use StrongCryptographicProvider with a 128‑bit key, and saves the upgraded workbook; otherwise it copies the file unchanged.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Input file path is required.");
                Console.WriteLine("Usage: LegacyEncryptionUpgrade.exe <inputFilePath> [password] [outputFilePath]");
                return;
            }

            string inputPath = args[0];
            string password = args.Length >= 2 ? args[1] : null;
            string outputPath = args.Length >= 3
                ? args[2]
                : Path.Combine(
                    Path.GetDirectoryName(inputPath) ?? string.Empty,
                    Path.GetFileNameWithoutExtension(inputPath) + "_upgraded.xlsx");

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: File \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
            try
            {
                string outDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }
            }
            catch (Exception dirEx)
            {
                Console.WriteLine($"Failed to create output directory: {dirEx.Message}");
                return;
            }

            try
            {
                // Prepare load options – set password if supplied
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Auto);
                if (!string.IsNullOrEmpty(password))
                {
                    loadOptions.Password = password;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath, loadOptions);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Determine encryption status
                bool isEncrypted = !string.IsNullOrEmpty(workbook.Settings.Password);

                // Try to obtain the actual encryption type via reflection (may not exist in older SDKs)
                EncryptionType currentEncryption = default;
                var encryptionProp = workbook.Settings.GetType().GetProperty("EncryptionType");
                if (encryptionProp != null)
                {
                    object value = encryptionProp.GetValue(workbook.Settings);
                    if (value is EncryptionType et)
                    {
                        currentEncryption = et;
                    }
                }

                Console.WriteLine($"Encryption detected: {(isEncrypted ? "Yes" : "No")}");
                if (isEncrypted)
                {
                    Console.WriteLine($"Current encryption type: {currentEncryption}");
                }

                // Target encryption (latest standard)
                EncryptionType targetEncryption = EncryptionType.StrongCryptographicProvider;
                int targetKeyLength = 128; // Minimum key length for strong provider

                bool needsUpgrade = isEncrypted && currentEncryption != targetEncryption;

                if (needsUpgrade)
                {
                    Console.WriteLine("Legacy encryption detected. Upgrading to the latest encryption standard...");

                    // Preserve the original password
                    string originalPassword = workbook.Settings.Password;

                    // Apply new encryption options
                    workbook.SetEncryptionOptions(targetEncryption, targetKeyLength);
                    workbook.Settings.Password = originalPassword; // re‑apply password

                    // Save upgraded workbook
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook upgraded and saved to \"{outputPath}\" using {targetEncryption} ({targetKeyLength}‑bit).");
                }
                else if (isEncrypted)
                {
                    Console.WriteLine("Workbook is already using the latest encryption. No upgrade needed.");

                    // Save copy if output path differs from input
                    if (!string.Equals(Path.GetFullPath(inputPath), Path.GetFullPath(outputPath), StringComparison.OrdinalIgnoreCase))
                    {
                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Workbook copied to \"{outputPath}\" without changes.");
                    }
                }
                else
                {
                    Console.WriteLine("Workbook is not encrypted. No action required.");

                    // Save copy if output path differs from input
                    if (!string.Equals(Path.GetFullPath(inputPath), Path.GetFullPath(outputPath), StringComparison.OrdinalIgnoreCase))
                    {
                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Unencrypted workbook saved to \"{outputPath}\".");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
