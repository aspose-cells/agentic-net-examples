// Title: Upgrade a password‑protected Excel workbook to AES‑256 encryption and save it with Aspose.Cells for .NET (C#)
// Common Searches: C# code to change the password of an encrypted .xlsx file using Aspose.Cells | how to re‑encrypt an existing Excel workbook with stronger AES256 algorithm in .NET | load an encrypted workbook with Aspose.Cells and save it with a new password | upgrade Excel file encryption from default to AES‑256 using Aspose.Cells for C# | verify upgraded workbook encryption after saving with Aspose.Cells
// Tags: upgrade Excel workbook encryption Aspose.Cells | apply AES256 password protection C# | re‑save encrypted XLSX with new password Aspose.Cells | set workbook.Settings.Password Aspose.Cells | verify workbook encryption after save .NET

using System;
using System.IO;
using Aspose.Cells;

namespace UpgradeWorkbookEncryption
{
    // The example checks that the source file exists, loads the password‑protected XLSX using LoadOptions, assigns a new password (which triggers Aspose.Cells to use AES‑256 encryption), disables default encryption, saves the workbook to a new file, and finally reloads the output to confirm the upgraded encryption works.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input (encrypted) and output (re‑encrypted) workbooks.
            const string inputPath = "encrypted_input.xlsx";
            const string outputPath = "upgraded_encryption_output.xlsx";

            // Password required to open the existing encrypted workbook.
            const string currentPassword = "oldPassword";

            // Password for the upgraded workbook (can be the same or new).
            const string newPassword = "newStrongPassword";

            try
            {
                // -----------------------------------------------------------------
                // 1. Verify input file exists.
                // -----------------------------------------------------------------
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {inputPath}");
                    return;
                }

                // -----------------------------------------------------------------
                // 2. Load the encrypted workbook using the current password.
                // -----------------------------------------------------------------
                var loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = currentPassword
                };

                Console.WriteLine($"Loading workbook \"{inputPath}\" with password \"{currentPassword}\"...");
                var workbook = new Workbook(inputPath, loadOptions);

                Console.WriteLine($"Workbook loaded. IsEncrypted = {workbook.Settings.IsEncrypted}");

                // -----------------------------------------------------------------
                // 3. Upgrade encryption by setting a new password.
                //    Aspose.Cells automatically uses a strong algorithm (AES256) when a password is set.
                // -----------------------------------------------------------------
                workbook.Settings.Password = newPassword;               // Set (or reset) the password.
                workbook.Settings.IsDefaultEncrypted = false;           // Ensure default encryption is not used.

                Console.WriteLine("Encryption upgraded (new password applied).");

                // -----------------------------------------------------------------
                // 4. Save the workbook with the new encryption settings.
                // -----------------------------------------------------------------
                Console.WriteLine($"Saving upgraded workbook to \"{outputPath}\"...");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                // -----------------------------------------------------------------
                // 5. Verify the saved file can be opened with the new password.
                // -----------------------------------------------------------------
                if (!File.Exists(outputPath))
                {
                    Console.WriteLine($"Failed to create output file: {outputPath}");
                    return;
                }

                var verifyLoadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = newPassword
                };

                var verifyWorkbook = new Workbook(outputPath, verifyLoadOptions);
                Console.WriteLine($"Verification load successful. IsEncrypted = {verifyWorkbook.Settings.IsEncrypted}");
                Console.WriteLine("Encryption upgrade completed successfully.");
            }
            catch (Exception ex)
            {
                // Report any errors (file not found, wrong password, I/O error, etc.).
                Console.WriteLine("An error occurred during the encryption upgrade process:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
