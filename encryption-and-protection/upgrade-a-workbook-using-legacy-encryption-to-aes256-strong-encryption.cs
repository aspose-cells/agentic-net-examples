// Title: Upgrade a legacy‑encrypted Excel workbook to AES‑256 strong encryption using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells upgrade legacy encrypted XLSX to AES-256 encryption | load password‑protected Excel file and re‑encrypt with StrongCryptographicProvider using Aspose.Cells | change workbook password and set 256‑bit encryption in Aspose.Cells .NET | convert old Excel encryption to AES‑256 with Aspose.Cells example | verify upgraded AES‑256 encrypted workbook using Aspose.Cells C#
// Tags: upgrade workbook encryption AES-256 Aspose.Cells | load legacy encrypted Excel password Aspose.Cells | set StrongCryptographicProvider encryption C# | re‑encrypt Excel file with new password Aspose.Cells | verify AES-256 encrypted workbook Aspose.Cells

using System;
using Aspose.Cells;

namespace UpgradeWorkbookEncryption
{
    // The example loads a legacy‑encrypted XLSX workbook with its original password, assigns a new password, upgrades the protection to AES‑256 by calling SetEncryptionOptions with StrongCryptographicProvider and a 256‑bit key, saves the file, and then confirms the upgrade by reopening the saved workbook with the new password and reading a cell value.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input (legacy encrypted) and output (AES‑256 encrypted) workbooks
            const string inputFilePath = "LegacyEncrypted.xlsx";
            const string outputFilePath = "UpgradedAES256.xlsx";

            // Password used for the legacy encrypted workbook
            const string legacyPassword = "oldPassword";

            // New password to protect the workbook after upgrading
            const string newPassword = "newStrongPassword";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the legacy‑encrypted workbook using the legacy password
                // -----------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = legacyPassword
                };

                Workbook workbook = new Workbook(inputFilePath, loadOptions);
                Console.WriteLine("Legacy encrypted workbook loaded successfully.");

                // ---------------------------------------------------------------
                // 2. Set the new password and upgrade encryption to AES‑256 (Strong)
                // ---------------------------------------------------------------
                // Assign the new password that will protect the workbook
                workbook.Settings.Password = newPassword;

                // Upgrade encryption: use StrongCryptographicProvider with a 256‑bit key
                workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 256);
                Console.WriteLine("Encryption options set to AES‑256 (Strong Cryptographic Provider).");

                // ---------------------------------------------------------------
                // 3. Save the workbook with the new encryption
                // ---------------------------------------------------------------
                workbook.Save(outputFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with upgraded encryption to \"{outputFilePath}\".");

                // ---------------------------------------------------------------
                // 4. Verify the upgrade by loading the saved file with the new password
                // ---------------------------------------------------------------
                LoadOptions verifyLoadOptions = new LoadOptions
                {
                    Password = newPassword
                };

                Workbook verifyWorkbook = new Workbook(outputFilePath, verifyLoadOptions);
                Console.WriteLine("Verification succeeded: upgraded workbook opened with new password.");

                // Optional: display a simple cell value to prove the workbook is functional
                string sampleValue = verifyWorkbook.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine($"Sample cell A1 value after upgrade: \"{sampleValue}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the encryption upgrade process:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
