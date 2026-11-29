// Title: Calculate and compare SHA-256 checksums of a password‑protected Excel workbook before and after decryption using Aspose.Cells for C#
// Common Searches: how to compute SHA-256 hash of an Aspose.Cells workbook in C# | verify integrity of an encrypted Excel file after decryption with Aspose.Cells | Aspose.Cells C# example for checksum validation of password protected workbook | compare original and decrypted workbook hashes using Aspose.Cells | C# code to generate checksum of encrypted XLSX and validate after loading
// Tags: compute SHA-256 checksum Aspose.Cells workbook | encrypt Excel workbook with password Aspose.Cells | load password protected workbook LoadOptions C# | save workbook to memory stream Aspose.Cells | verify workbook data integrity after decryption

using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;

namespace WorkbookChecksumDemo
{
    // The example creates a sample workbook, calculates its SHA‑256 hash, encrypts it with a password, saves it, reloads it using LoadOptions with the password, recomputes the hash of the decrypted workbook, and confirms that the original and decrypted hashes match to ensure data integrity.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the files
            const string encryptedFilePath = "encrypted_workbook.xlsx";

            // Password to protect the workbook
            const string password = "Secret123";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook and fill it with some data
                // ------------------------------------------------------------
                Workbook originalWorkbook = new Workbook();
                Worksheet sheet = originalWorkbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(2.5);
                cells["A3"].PutValue("Orange");
                cells["B3"].PutValue(1.8);
                cells["A4"].PutValue("Total:");
                cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that values are materialized
                originalWorkbook.CalculateFormula();

                // ------------------------------------------------------------
                // 2. Compute checksum of the original (unencrypted) workbook
                // ------------------------------------------------------------
                byte[] originalBytes = SaveWorkbookToBytes(originalWorkbook, false, null);
                string originalChecksum = ComputeSha256Checksum(originalBytes);
                Console.WriteLine($"Original workbook checksum (SHA-256): {originalChecksum}");

                // ------------------------------------------------------------
                // 3. Encrypt the workbook with a password and save to disk
                // ------------------------------------------------------------
                originalWorkbook.Settings.Password = password;
                originalWorkbook.Save(encryptedFilePath, SaveFormat.Xlsx);
                Console.WriteLine($"Encrypted workbook saved to '{encryptedFilePath}'.");

                // Optional: compute checksum of the encrypted file (will differ)
                byte[] encryptedBytes = File.ReadAllBytes(encryptedFilePath);
                string encryptedChecksum = ComputeSha256Checksum(encryptedBytes);
                Console.WriteLine($"Encrypted file checksum (SHA-256): {encryptedChecksum}");

                // ------------------------------------------------------------
                // 4. Load the encrypted workbook using the password
                // ------------------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };
                Workbook decryptedWorkbook = new Workbook(encryptedFilePath, loadOptions);

                // ------------------------------------------------------------
                // 5. Compute checksum of the decrypted workbook (saved without password)
                // ------------------------------------------------------------
                byte[] decryptedBytes = SaveWorkbookToBytes(decryptedWorkbook, false, null);
                string decryptedChecksum = ComputeSha256Checksum(decryptedBytes);
                Console.WriteLine($"Decrypted workbook checksum (SHA-256): {decryptedChecksum}");

                // ------------------------------------------------------------
                // 6. Verify data consistency
                // ------------------------------------------------------------
                if (originalChecksum.Equals(decryptedChecksum, StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("SUCCESS: Checksums match. Data integrity verified after decryption.");
                }
                else
                {
                    Console.WriteLine("FAILURE: Checksums do NOT match. Data may have been altered.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="workbook">The workbook to save.</param>
        /// <param name="usePassword">Whether to apply the workbook's password during save.</param>
        /// <param name="password">Optional password; if null, the workbook's existing password is used.</param>
        /// <returns>Byte array containing the workbook data.</returns>
        private static byte[] SaveWorkbookToBytes(Workbook workbook, bool usePassword, string password)
        {
            using (MemoryStream ms = new MemoryStream())
            {
                if (usePassword && !string.IsNullOrEmpty(password))
                {
                    // Temporarily set the password for this save operation
                    string originalPwd = workbook.Settings.Password;
                    workbook.Settings.Password = password;
                    workbook.Save(ms, SaveFormat.Xlsx);
                    workbook.Settings.Password = originalPwd; // restore original setting
                }
                else
                {
                    // Ensure no password is applied
                    string originalPwd = workbook.Settings.Password;
                    workbook.Settings.Password = null;
                    workbook.Save(ms, SaveFormat.Xlsx);
                    workbook.Settings.Password = originalPwd; // restore original setting
                }

                return ms.ToArray();
            }
        }

        /// <summary>
        /// Computes the SHA-256 checksum of a byte array and returns it as a hex string.
        /// </summary>
        private static string ComputeSha256Checksum(byte[] data)
        {
            using (SHA256 sha = SHA256.Create())
            {
                byte[] hash = sha.ComputeHash(data);
                return BitConverter.ToString(hash).Replace("-", string.Empty);
            }
        }
    }
}
