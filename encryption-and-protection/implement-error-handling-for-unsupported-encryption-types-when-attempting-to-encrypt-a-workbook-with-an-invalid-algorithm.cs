// Title: How to catch and handle unsupported encryption type errors when encrypting an Excel workbook with Aspose.Cells for .NET
// Common Searches: Aspose.Cells SetEncryptionOptions throws exception for an invalid EncryptionType enum value | C# sample for detecting unsupported encryption algorithm during Excel workbook encryption | handle Aspose.Cells encryption error when using an unknown EncryptionType | validate encryption type before calling SetEncryptionOptions in Aspose.Cells | verify password‑protected workbook after encrypting with Aspose.Cells
// Tags: Aspose.Cells workbook encryption exception handling | SetEncryptionOptions invalid enum error C# | encrypt Excel workbook with StrongCryptographicProvider Aspose.Cells | C# validate encryption algorithm before workbook save | load password-protected workbook Aspose.Cells LoadOptions | error handling for unsupported encryption algorithms Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsEncryptionDemo
{
    // Demonstrates creating a workbook, intentionally using an out‑of‑range EncryptionType to trigger an exception, catching and reporting the error, then correctly encrypting with StrongCryptographicProvider, saving the file, and finally loading the encrypted workbook with the password to verify successful encryption.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output files
            string validEncryptedPath = "EncryptedWorkbook_Valid.xlsx";
            string invalidEncryptedPath = "EncryptedWorkbook_Invalid.xlsx";

            // Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";
            sheet.Cells["A1"].PutValue("Encryption Demo");
            sheet.Cells["A2"].PutValue(DateTime.Now);

            // Set a password that will be used for encryption
            workbook.Settings.Password = "SecretPassword";

            // -----------------------------------------------------------------
            // 1. Attempt to encrypt with an unsupported/invalid encryption type
            // -----------------------------------------------------------------
            try
            {
                // The EncryptionType enum does not have a value for 999.
                // Casting an out‑of‑range integer simulates an unsupported algorithm.
                EncryptionType invalidEncryption = (EncryptionType)999;
                int keyLength = 128; // Typical key length, but irrelevant here

                Console.WriteLine("Attempting encryption with an invalid algorithm...");

                // This call is expected to throw an exception because the enum value is not supported.
                workbook.SetEncryptionOptions(invalidEncryption, keyLength);

                // If no exception is thrown (unlikely), try to save the workbook.
                workbook.Save(invalidEncryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved (unexpected) to {invalidEncryptedPath}");
            }
            catch (Exception ex)
            {
                // Catch the specific Aspose.Cells exception if available, otherwise generic.
                Console.WriteLine("Error: Unsupported encryption type detected.");
                Console.WriteLine($"Exception Message: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 2. Encrypt with a supported algorithm (for comparison)
            // -----------------------------------------------------------------
            try
            {
                // Use a valid encryption type – StrongCryptographicProvider is widely supported.
                EncryptionType validEncryption = EncryptionType.StrongCryptographicProvider;
                int keyLength = 128; // 128‑bit key

                Console.WriteLine("\nEncrypting workbook with a supported algorithm...");

                // Apply encryption options
                workbook.SetEncryptionOptions(validEncryption, keyLength);

                // Save the encrypted workbook
                workbook.Save(validEncryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook successfully encrypted and saved to {validEncryptedPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unexpected error during valid encryption:");
                Console.WriteLine($"Exception Message: {ex.Message}");
            }

            // -----------------------------------------------------------------
            // 3. Verify that the encrypted file can be opened with the password
            // -----------------------------------------------------------------
            try
            {
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = "SecretPassword"
                };

                Workbook loaded = new Workbook(validEncryptedPath, loadOptions);
                Console.WriteLine("\nVerification: Encrypted workbook loaded successfully.");
                Console.WriteLine($"First cell value: {loaded.Worksheets[0].Cells["A1"].StringValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to load the encrypted workbook:");
                Console.WriteLine($"Exception Message: {ex.Message}");
            }
        }
    }
}
