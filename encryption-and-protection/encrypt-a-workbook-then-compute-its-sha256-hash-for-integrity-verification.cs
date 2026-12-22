// Title: Encrypt an Excel workbook with AES‑128 password protection using Aspose.Cells for .NET and calculate its SHA‑256 hash
// Common Searches: C# how to apply AES‑128 encryption to an Excel file with Aspose.Cells and set a password | Aspose.Cells compute SHA‑256 hash of a saved workbook for integrity verification | load password‑protected Excel workbook using Aspose.Cells LoadOptions in .NET | example code for encrypting and hashing an .xlsx file with Aspose.Cells
// Tags: Aspose.Cells workbook AES encryption | C# SHA256 hash of encrypted Excel file | password protected Excel workbook loading with Aspose.Cells | Excel file integrity check using SHA256 | Aspose.Cells encryption and hash sample

using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;
using Aspose.Cells.DigitalSignatures; // Not needed for encryption but included for completeness

namespace AsposeCellsEncryptionHashDemo
{
    // Shows how to create a workbook, protect it with a password and AES‑128 encryption via Aspose.Cells, save the encrypted file, compute its SHA‑256 hash for integrity verification, and reopen the workbook using the password to confirm successful decryption.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the workbook files
            string originalFilePath = "OriginalWorkbook.xlsx";
            string encryptedFilePath = "EncryptedWorkbook.xlsx";

            try
            {
                // -------------------------------------------------
                // 1. Create a simple workbook and add sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";
                sheet.Cells["A1"].PutValue("Item");
                sheet.Cells["B1"].PutValue("Quantity");
                sheet.Cells["A2"].PutValue("Apples");
                sheet.Cells["B2"].PutValue(10);
                sheet.Cells["A3"].PutValue("Oranges");
                sheet.Cells["B3"].PutValue(15);

                // Save the original (unprotected) workbook – this is optional
                workbook.Save(originalFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Original workbook saved to '{originalFilePath}'.");

                // -------------------------------------------------
                // 2. Apply password protection and encryption options
                // -------------------------------------------------
                // Set the password that will be required to open the file
                workbook.Settings.Password = "MySecretPassword";

                // Choose a strong encryption type and key length (e.g., AES 128-bit)
                workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

                // Save the encrypted workbook
                workbook.Save(encryptedFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Encrypted workbook saved to '{encryptedFilePath}'.");

                // -------------------------------------------------
                // 3. Compute SHA‑256 hash of the encrypted file
                // -------------------------------------------------
                byte[] hashBytes = ComputeSha256Hash(encryptedFilePath);
                string hashHex = BitConverter.ToString(hashBytes).Replace("-", string.Empty);
                Console.WriteLine($"SHA‑256 hash of encrypted workbook: {hashHex}");

                // -------------------------------------------------
                // 4. Verify that the encrypted workbook can be opened with the password
                // -------------------------------------------------
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = "MySecretPassword"
                };
                Workbook loadedWorkbook = new Workbook(encryptedFilePath, loadOptions);
                Console.WriteLine("Encrypted workbook successfully opened with the provided password.");

                // Optional: display a cell value to prove the workbook is loaded correctly
                string loadedValue = loadedWorkbook.Worksheets[0].Cells["A2"].StringValue;
                Console.WriteLine($"Loaded cell A2 value: {loadedValue}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path to the file.</param>
        /// <returns>Byte array containing the SHA‑256 hash.</returns>
        private static byte[] ComputeSha256Hash(string filePath)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"File not found: {filePath}");

            using (FileStream stream = File.OpenRead(filePath))
            using (SHA256 sha256 = SHA256.Create())
            {
                return sha256.ComputeHash(stream);
            }
        }
    }
}
