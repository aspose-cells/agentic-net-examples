using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine input and output directories.
        string inputDir = args.Length > 0 ? args[0] : "InputOds";
        string outputDir = args.Length > 1 ? args[1] : "EncryptedOds";

        Console.WriteLine($"Input directory: {Path.GetFullPath(inputDir)}");
        Console.WriteLine($"Output directory: {Path.GetFullPath(outputDir)}");

        if (!Directory.Exists(inputDir))
        {
            Console.Error.WriteLine($"Error: Input directory does not exist: {inputDir}");
            return;
        }

        Directory.CreateDirectory(outputDir);

        string[] odsFiles = Directory.GetFiles(inputDir, "*.ods", SearchOption.TopDirectoryOnly);
        if (odsFiles.Length == 0)
        {
            Console.WriteLine("No ODS files found to process.");
            return;
        }

        foreach (string filePath in odsFiles)
        {
            string fileName = Path.GetFileNameWithoutExtension(filePath);
            Console.WriteLine($"\nProcessing file: {fileName}.ods");

            try
            {
                // Derive a password from the filename using SHA256.
                string password = DerivePasswordFromFileName(fileName);
                Console.WriteLine($"Derived password (first 16 chars of SHA256): {password}");

                // Load the ODS workbook.
                Workbook workbook = new Workbook(filePath);
                Console.WriteLine("Workbook loaded successfully.");

                // Set the password for encryption.
                workbook.Settings.Password = password;
                Console.WriteLine("Password applied to workbook settings.");

                // Save the encrypted workbook to the output directory.
                string outputPath = Path.Combine(outputDir, Path.GetFileName(filePath));
                workbook.Save(outputPath, SaveFormat.Ods);
                Console.WriteLine($"Encrypted workbook saved to: {outputPath}");

                // Verify that the saved file is indeed encrypted.
                VerifyEncryption(outputPath, password);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to process '{filePath}'. Exception: {ex.Message}");
            }
        }

        Console.WriteLine("\nBatch processing completed.");
    }

    /// <summary>
    /// Generates a deterministic password from a file name using SHA256.
    /// The password is the first 16 hexadecimal characters of the hash.
    /// </summary>
    private static string DerivePasswordFromFileName(string fileName)
    {
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] hashBytes = sha256.ComputeHash(Encoding.UTF8.GetBytes(fileName));
            StringBuilder sb = new StringBuilder();
            foreach (byte b in hashBytes)
            {
                sb.Append(b.ToString("x2"));
            }
            // Use first 16 characters (8 bytes) as the password.
            return sb.ToString().Substring(0, 16);
        }
    }

    /// <summary>
    /// Attempts to reload the saved workbook with the provided password and reports the encryption status.
    /// </summary>
    private static void VerifyEncryption(string encryptedFilePath, string password)
    {
        try
        {
            LoadOptions loadOptions = new LoadOptions
            {
                Password = password
            };
            Workbook loaded = new Workbook(encryptedFilePath, loadOptions);
            bool isEncrypted = loaded.Settings.IsEncrypted;
            Console.WriteLine($"Verification: Workbook IsEncrypted = {isEncrypted}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Verification failed for '{encryptedFilePath}'. Exception: {ex.Message}");
        }
    }
}