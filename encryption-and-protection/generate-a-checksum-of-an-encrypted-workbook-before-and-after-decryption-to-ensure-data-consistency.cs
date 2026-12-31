using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;

namespace WorkbookChecksumDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string originalPath = "OriginalWorkbook.xlsx";
            string encryptedPath = "EncryptedWorkbook.xlsx";
            string decryptedPath = "DecryptedWorkbook.xlsx";

            // Password to encrypt the workbook
            const string password = "StrongPassword123";

            try
            {
                // -------------------------------------------------
                // 1. Create a sample workbook with some data
                // -------------------------------------------------
                Workbook originalWorkbook = new Workbook();
                Worksheet sheet = originalWorkbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // Populate some cells
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Charlie");

                // Save the original (unencrypted) workbook
                originalWorkbook.Save(originalPath, SaveFormat.Xlsx);
                Console.WriteLine($"Original workbook saved to '{originalPath}'.");

                // -------------------------------------------------
                // 2. Encrypt the workbook with a password
                // -------------------------------------------------
                Workbook encryptedWorkbook = new Workbook(originalPath);
                // Set the password – this encrypts the file on save
                encryptedWorkbook.Settings.Password = password;
                encryptedWorkbook.Save(encryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Encrypted workbook saved to '{encryptedPath}'.");

                // -------------------------------------------------
                // 3. Compute checksum of the encrypted file
                // -------------------------------------------------
                string encryptedChecksum = ComputeSha256Checksum(encryptedPath);
                Console.WriteLine($"Checksum of encrypted workbook: {encryptedChecksum}");

                // -------------------------------------------------
                // 4. Load the encrypted workbook using the password
                // -------------------------------------------------
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };
                Workbook loadedEncrypted = new Workbook(encryptedPath, loadOptions);
                Console.WriteLine("Encrypted workbook loaded successfully with password.");

                // -------------------------------------------------
                // 5. Remove encryption (clear password) and save decrypted copy
                // -------------------------------------------------
                loadedEncrypted.Settings.Password = null; // clearing password removes encryption
                loadedEncrypted.Save(decryptedPath, SaveFormat.Xlsx);
                Console.WriteLine($"Decrypted workbook saved to '{decryptedPath}'.");

                // -------------------------------------------------
                // 6. Compute checksum of the decrypted file
                // -------------------------------------------------
                string decryptedChecksum = ComputeSha256Checksum(decryptedPath);
                Console.WriteLine($"Checksum of decrypted workbook: {decryptedChecksum}");

                // -------------------------------------------------
                // 7. Compare checksums to verify data consistency
                // -------------------------------------------------
                if (encryptedChecksum.Equals(decryptedChecksum, StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine("SUCCESS: Checksums match. Data integrity verified after decryption.");
                }
                else
                {
                    Console.WriteLine("WARNING: Checksums differ. Data may have been altered during encryption/decryption.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup of temporary files
                // Uncomment the following lines if you want to delete the files after execution
                //TryDeleteFile(originalPath);
                //TryDeleteFile(encryptedPath);
                //TryDeleteFile(decryptedPath);
            }
        }

        /// <summary>
        /// Computes the SHA-256 checksum of a file and returns it as a hexadecimal string.
        /// </summary>
        /// <param name="filePath">Full path to the file.</param>
        /// <returns>Hexadecimal representation of the SHA-256 hash.</returns>
        private static string ComputeSha256Checksum(string filePath)
        {
            if (!File.Exists(filePath))
                throw new FileNotFoundException($"File not found: {filePath}");

            using (FileStream stream = File.OpenRead(filePath))
            using (SHA256 sha256 = SHA256.Create())
            {
                byte[] hash = sha256.ComputeHash(stream);
                return BitConverter.ToString(hash).Replace("-", string.Empty);
            }
        }

        /// <summary>
        /// Attempts to delete a file, ignoring any exceptions.
        /// </summary>
        /// <param name="path">Path of the file to delete.</param>
        private static void TryDeleteFile(string path)
        {
            try
            {
                if (File.Exists(path))
                {
                    File.Delete(path);
                    Console.WriteLine($"Deleted temporary file: {path}");
                }
            }
            catch
            {
                // Suppress any errors during cleanup
            }
        }
    }
}