using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffEncryption
{
    class Program
    {
        /// <summary>
        /// Entry point.
        /// Expected arguments:
        /// 1. Path to the source Excel workbook (e.g., input.xlsx)
        /// 2. Path to the directory where the encrypted file will be stored
        /// 3. Password used for AES encryption
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: AsposeCellsTiffEncryption <inputExcelPath> <secureOutputDirectory> <encryptionPassword>");
                return;
            }

            string inputExcelPath = args[0];
            string secureOutputDirectory = args[1];
            string encryptionPassword = args[2];

            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: Input file '{inputExcelPath}' does not exist.");
                return;
            }

            try
            {
                // Ensure the secure output directory exists
                Directory.CreateDirectory(secureOutputDirectory);

                // Load the workbook
                Workbook workbook = new Workbook(inputExcelPath);

                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook does not contain any worksheets.");
                    return;
                }

                // Configure TIFF rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // Render the first worksheet to a temporary TIFF file
                string tempTiffPath = Path.Combine(Path.GetTempPath(), $"temp_{Guid.NewGuid()}.tiff");
                try
                {
                    SheetRender renderer = new SheetRender(workbook.Worksheets[0], options);
                    renderer.ToTiff(tempTiffPath);
                    Console.WriteLine($"TIFF file generated at: {tempTiffPath}");
                }
                catch (Exception renderEx)
                {
                    Console.WriteLine($"Error during TIFF rendering: {renderEx.Message}");
                    return;
                }

                // Encrypt the TIFF file using AES
                string encryptedFilePath = Path.Combine(secureOutputDirectory, "output.tiff.enc");
                try
                {
                    EncryptFileAes(tempTiffPath, encryptedFilePath, encryptionPassword);
                    Console.WriteLine($"Encrypted file saved at: {encryptedFilePath}");
                }
                catch (Exception encEx)
                {
                    Console.WriteLine($"Error during encryption: {encEx.Message}");
                }
                finally
                {
                    // Clean up temporary TIFF
                    try
                    {
                        if (File.Exists(tempTiffPath))
                        {
                            File.Delete(tempTiffPath);
                        }
                    }
                    catch (Exception delEx)
                    {
                        Console.WriteLine($"Warning: Unable to delete temporary file. {delEx.Message}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Encrypts the source file using AES (CBC mode with PKCS7 padding).
        /// The output file format: [16-byte salt][16-byte IV][ciphertext].
        /// </summary>
        /// <param name="inputFilePath">Path to the plaintext file.</param>
        /// <param name="outputFilePath">Path where the encrypted file will be written.</param>
        /// <param name="password">Password used to derive the encryption key.</param>
        private static void EncryptFileAes(string inputFilePath, string outputFilePath, string password)
        {
            // Generate a random 16‑byte salt
            byte[] salt = new byte[16];
            using (RandomNumberGenerator rng = RandomNumberGenerator.Create())
            {
                rng.GetBytes(salt);
            }

            // Derive a 256‑bit key using PBKDF2 (Rfc2898DeriveBytes)
            const int iterations = 100_000;
            using (var keyDerivation = new Rfc2898DeriveBytes(password, salt, iterations, HashAlgorithmName.SHA256))
            {
                byte[] key = keyDerivation.GetBytes(32); // 256 bits

                using (Aes aes = Aes.Create())
                {
                    aes.KeySize = 256;
                    aes.Key = key;
                    aes.Mode = CipherMode.CBC;
                    aes.Padding = PaddingMode.PKCS7;
                    aes.GenerateIV(); // Random IV

                    using (FileStream inputFs = new FileStream(inputFilePath, FileMode.Open, FileAccess.Read))
                    using (FileStream outputFs = new FileStream(outputFilePath, FileMode.Create, FileAccess.Write))
                    {
                        // Write salt and IV at the beginning of the file for later decryption
                        outputFs.Write(salt, 0, salt.Length);
                        outputFs.Write(aes.IV, 0, aes.IV.Length);

                        using (CryptoStream cryptoStream = new CryptoStream(outputFs, aes.CreateEncryptor(), CryptoStreamMode.Write))
                        {
                            inputFs.CopyTo(cryptoStream);
                        }
                    }
                }
            }
        }
    }
}