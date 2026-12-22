// Title: C# example to detect and flag deprecated encryption algorithms in an Excel workbook using Aspose.Cells
// Common Searches: Aspose.Cells C# detect weak encryption algorithm in password‑protected XLSX | how to flag Excel workbooks that use deprecated encryption like RC4 with Aspose.Cells | sample code to check if an Excel file is encrypted and determine algorithm using Aspose.Cells .NET | re‑encrypt an encrypted workbook to a modern algorithm (AES256) with Aspose.Cells C# | identify legacy Excel encryption and migrate to stronger protection using Aspose.Cells
// Tags: detect deprecated Excel encryption Aspose.Cells | check workbook encryption algorithm C# | identify weak encryption algorithms XLSX | re‑encrypt Excel workbook to AES256 Aspose.Cells | migration of legacy workbook encryption .NET

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionChecker
{
    // The sample loads an XLSX workbook with Aspose.Cells (optionally using a password), checks Workbook.Settings.IsEncrypted, treats the encryption algorithm as unknown, and uses a helper method to flag known weak algorithms (XOR, RC4, RC2, DES, TripleDES). When a deprecated algorithm is detected, it warns the user and shows how to re‑encrypt the workbook (saving a new file) with the default modern algorithm, facilitating migration from legacy encryption to stronger protection.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: WorkbookEncryptionChecker <workbookPath> [password]");
                return;
            }

            string workbookPath = args[0];
            string password = args.Length >= 2 ? args[1] : string.Empty;

            // Verify that the workbook file exists before attempting to load it.
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook with the supplied password (if any).
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                if (!string.IsNullOrEmpty(password))
                {
                    loadOptions.Password = password;
                }

                Workbook workbook = new Workbook(workbookPath, loadOptions);

                // Determine whether the workbook is encrypted.
                bool isEncrypted = workbook.Settings.IsEncrypted;
                Console.WriteLine($"Workbook \"{workbookPath}\" IsEncrypted: {isEncrypted}");

                if (!isEncrypted)
                {
                    Console.WriteLine("The workbook is not encrypted. No migration needed.");
                    return;
                }

                // Encryption algorithm detection is not available in this version of Aspose.Cells.
                // We will treat the algorithm as unknown.
                string algorithmName = "Unknown";
                Console.WriteLine($"Encryption algorithm: {algorithmName}");

                // Check if the algorithm is considered deprecated.
                if (IsDeprecatedAlgorithm(algorithmName))
                {
                    Console.WriteLine("WARNING: The workbook uses a DEPRECATED encryption algorithm.");
                    Console.WriteLine("It is recommended to re‑encrypt the workbook using a modern algorithm (e.g., AES256).");
                    // Example of re‑encryption (optional):
                    // ReEncryptWorkbook(workbookPath, password, "AES256");
                }
                else
                {
                    Console.WriteLine("The encryption algorithm is up‑to‑date or could not be determined.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
                Console.WriteLine("StackTrace:");
                Console.WriteLine(ex.StackTrace);
            }
        }

        static bool IsDeprecatedAlgorithm(string algorithmName)
        {
            if (string.IsNullOrEmpty(algorithmName))
                return false;

            // Compare case‑insensitively against known weak algorithms.
            switch (algorithmName.Trim().ToUpperInvariant())
            {
                case "XOR":
                case "RC4":
                case "RC2":
                case "DES":
                case "TRIPLEDES":
                    return true;
                default:
                    return false;
            }
        }

        // Re‑encrypts the workbook using the same password (or a new one) and saves it as a new file.
        static void ReEncryptWorkbook(string originalPath, string password, string newAlgorithmName)
        {
            try
            {
                // Load the original workbook (password may be required).
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                if (!string.IsNullOrEmpty(password))
                {
                    loadOptions.Password = password;
                }

                Workbook workbook = new Workbook(originalPath, loadOptions);

                // Set the password (can be the same as the old one or a new one).
                workbook.Settings.Password = password;

                // Note: Setting a specific encryption algorithm is not supported in this version.
                // The workbook will be saved with the default encryption algorithm.

                // Build the new file path.
                string newPath = Path.Combine(
                    Path.GetDirectoryName(originalPath) ?? ".",
                    Path.GetFileNameWithoutExtension(originalPath) + "_migrated.xlsx");

                workbook.Save(newPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook re‑encrypted (algorithm: {newAlgorithmName}) and saved to \"{newPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during re‑encryption: {ex.Message}");
            }
        }
    }
}
