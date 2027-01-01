using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Required for ImageType, ColorDepth

namespace AsposeCellsTiffAesEncryption
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths (adjust as needed)
            string inputExcelPath = "input.xlsx";
            string tiffOutputPath = "output.tiff";
            string encryptedOutputPath = Path.Combine("Secure", "output_encrypted.bin");
            string keyPath = Path.Combine("Secure", "aes_key.bin");
            string ivPath = Path.Combine("Secure", "aes_iv.bin");

            try
            {
                // Ensure the secure directory exists
                Directory.CreateDirectory("Secure");

                // -----------------------------------------------------------------
                // 1. Load the workbook
                // -----------------------------------------------------------------
                if (!File.Exists(inputExcelPath))
                {
                    Console.WriteLine($"Error: Input Excel file not found at '{inputExcelPath}'.");
                    return;
                }

                Workbook workbook = new Workbook(inputExcelPath);

                // -----------------------------------------------------------------
                // 2. Render the first worksheet to a TIFF file
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    // Optional: set color depth to 24‑bit for richer images
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render only the first worksheet (index 0)
                SheetRender sheetRender = new SheetRender(workbook.Worksheets[0], imgOptions);
                sheetRender.ToTiff(tiffOutputPath);
                Console.WriteLine($"TIFF file generated at '{tiffOutputPath}'.");

                // -----------------------------------------------------------------
                // 3. Encrypt the TIFF file using AES (CBC mode, PKCS7 padding)
                // -----------------------------------------------------------------
                if (!File.Exists(tiffOutputPath))
                {
                    Console.WriteLine($"Error: TIFF file not found at '{tiffOutputPath}'.");
                    return;
                }

                using (Aes aes = Aes.Create())
                {
                    aes.KeySize = 256; // Use 256‑bit key
                    aes.Mode = CipherMode.CBC;
                    aes.Padding = PaddingMode.PKCS7;

                    // Generate a random key and IV
                    aes.GenerateKey();
                    aes.GenerateIV();

                    // Save key and IV for later decryption (in a real scenario store them securely)
                    File.WriteAllBytes(keyPath, aes.Key);
                    File.WriteAllBytes(ivPath, aes.IV);
                    Console.WriteLine($"AES key saved to '{keyPath}'.");
                    Console.WriteLine($"AES IV saved to '{ivPath}'.");

                    // Perform encryption
                    EncryptFile(tiffOutputPath, encryptedOutputPath, aes.Key, aes.IV);
                    Console.WriteLine($"Encrypted TIFF saved to '{encryptedOutputPath}'.");
                }

                // Optionally delete the plain TIFF if it must not remain on disk
                // File.Delete(tiffOutputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Encrypts the source file using AES and writes the ciphertext to the destination file.
        /// </summary>
        /// <param name="sourceFilePath">Path of the file to encrypt.</param>
        /// <param name="destFilePath">Path where the encrypted file will be written.</param>
        /// <param name="key">AES key (must match the key size of the algorithm).</param>
        /// <param name="iv">Initialization vector.</param>
        private static void EncryptFile(string sourceFilePath, string destFilePath, byte[] key, byte[] iv)
        {
            try
            {
                using (FileStream sourceStream = new FileStream(sourceFilePath, FileMode.Open, FileAccess.Read))
                using (FileStream destStream = new FileStream(destFilePath, FileMode.Create, FileAccess.Write))
                using (Aes aes = Aes.Create())
                {
                    aes.Key = key;
                    aes.IV = iv;
                    aes.Mode = CipherMode.CBC;
                    aes.Padding = PaddingMode.PKCS7;

                    using (CryptoStream cryptoStream = new CryptoStream(destStream, aes.CreateEncryptor(), CryptoStreamMode.Write))
                    {
                        sourceStream.CopyTo(cryptoStream);
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Encryption failed: {ex.Message}");
                throw;
            }
        }
    }
}