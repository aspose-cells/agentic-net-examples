using System;
using System.IO;
using System.Text;
using System.Security.Cryptography;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a workbook and populate some data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            cells["A1"].PutValue("Item");
            cells["B1"].PutValue("Price");
            cells["A2"].PutValue("Apple");
            cells["B2"].PutValue(2.5);
            cells["A3"].PutValue("Orange");
            cells["B3"].PutValue(1.8);
            cells["A4"].PutValue("Total:");
            cells["B4"].Formula = "=SUM(B2:B3)";

            // Calculate formulas so that the total is evaluated
            workbook.CalculateFormula();

            // 2. Export the workbook (including the used range) to JSON
            JsonSaveOptions jsonOptions = new JsonSaveOptions(); // default options
            string json;
            using (MemoryStream ms = new MemoryStream())
            {
                workbook.Save(ms, jsonOptions);
                json = Encoding.UTF8.GetString(ms.ToArray());
            }

            Console.WriteLine("Generated JSON:");
            Console.WriteLine(json);

            // 3. Encrypt the JSON string with a password‑protected stream
            string password = "StrongPassword123!"; // In real scenarios obtain securely
            string encryptedFilePath = "EncryptedData.bin";

            EncryptStringToFile(json, password, encryptedFilePath);

            Console.WriteLine($"Encrypted JSON has been written to '{encryptedFilePath}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <summary>
    /// Encrypts a plain text string using AES-256-CBC with a password‑derived key.
    /// The output file format is: [8‑byte salt][16‑byte IV][ciphertext].
    /// </summary>
    /// <param name="plainText">The JSON string to encrypt.</param>
    /// <param name="password">The password used to derive the encryption key.</param>
    /// <param name="outputPath">Path of the file to write the encrypted data.</param>
    private static void EncryptStringToFile(string plainText, string password, string outputPath)
    {
        // Parameters for key derivation
        const int saltSize = 8;          // 64‑bit salt
        const int keySize = 32;          // 256‑bit key
        const int iterations = 100_000;  // PBKDF2 iterations

        // Generate a random salt
        byte[] salt = new byte[saltSize];
        using (RandomNumberGenerator rng = RandomNumberGenerator.Create())
        {
            rng.GetBytes(salt);
        }

        // Derive key and IV from password and salt
        byte[] key, iv;
        using (var pdb = new Rfc2898DeriveBytes(password, salt, iterations, HashAlgorithmName.SHA256))
        {
            key = pdb.GetBytes(keySize);
            iv = pdb.GetBytes(16); // AES block size = 128 bits
        }

        // Convert plain text to bytes (UTF‑8)
        byte[] plainBytes = Encoding.UTF8.GetBytes(plainText);

        // Encrypt using AES CBC with PKCS7 padding
        try
        {
            using (Aes aes = Aes.Create())
            {
                aes.KeySize = keySize * 8;
                aes.BlockSize = 128;
                aes.Mode = CipherMode.CBC;
                aes.Padding = PaddingMode.PKCS7;
                aes.Key = key;
                aes.IV = iv;

                using (FileStream fs = new FileStream(outputPath, FileMode.Create, FileAccess.Write))
                {
                    // Write salt and IV first so they can be used for decryption
                    fs.Write(salt, 0, salt.Length);
                    fs.Write(iv, 0, iv.Length);

                    using (CryptoStream cryptoStream = new CryptoStream(fs, aes.CreateEncryptor(), CryptoStreamMode.Write))
                    {
                        cryptoStream.Write(plainBytes, 0, plainBytes.Length);
                    }
                }
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Encryption failed: {ex.Message}");
            throw;
        }
    }
}