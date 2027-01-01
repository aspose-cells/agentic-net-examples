// Title: Batch encrypt Excel workbooks with random passwords using Aspose.Cells for .NET and store passwords in an AES‑encrypted JSON container
// Common Searches: C# program to batch encrypt .xlsx files with random passwords using Aspose.Cells | how to save Excel workbook passwords in an AES encrypted file in .NET | log encryption timestamps while protecting Excel files with Aspose.Cells | generate strong random passwords for Excel file protection in C# | verify workbook encryption after applying password with Aspose.Cells
// Tags: Aspose.Cells batch workbook encryption C# | random password generation for Excel protection | AES encrypted password container .NET | Excel workbook encryption audit log | verify encrypted workbook with Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using System.Text.Json;
using Aspose.Cells;

namespace WorkbookEncryptionTool
{
    // Simple POCO to hold encryption metadata
    // The utility scans a given folder (or the current directory) for supported Excel formats, creates a cryptographically strong 16‑character password for each file, applies the password via Aspose.Cells Workbook.Settings.Password, saves the encrypted copy with an _encrypted suffix, verifies the protection, logs the operation timestamp (without exposing the password), and records the original name, encrypted path, plain password, and UTC timestamp in a JSON list that is encrypted with AES‑CBC and persisted to passwords.dat.
    public class EncryptionInfo
    {
        public string FileName { get; set; } = string.Empty;          // Original file name (without path)
        public string EncryptedFilePath { get; set; } = string.Empty; // Path of the encrypted workbook
        public string Password { get; set; } = string.Empty;          // Plain password (will be stored encrypted in the container file)
        public DateTime TimestampUtc { get; set; } = DateTime.UtcNow; // When the encryption was performed (UTC)
    }

    class Program
    {
        // Path to the container that holds all passwords (encrypted with AES)
        private const string PasswordContainerPath = "passwords.dat";

        // Path to a simple text log file (unencrypted, for audit)
        private const string LogFilePath = "encryption.log";

        // AES key used for encrypting the password container (derived from a constant passphrase)
        private static readonly byte[] AesKey = SHA256.HashData(Encoding.UTF8.GetBytes("AsposeCellsPasswordKey"));

        static void Main(string[] args)
        {
            try
            {
                // Determine the folder that contains workbooks to encrypt
                string targetFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();
                if (!Directory.Exists(targetFolder))
                {
                    Console.WriteLine($"Error: Folder \"{targetFolder}\" does not exist.");
                    return;
                }

                // Load any existing encrypted password records
                List<EncryptionInfo> storedInfos = LoadPasswordContainer();

                // Process each Excel file in the folder (including subfolders)
                string[] workbookFiles = Directory.GetFiles(targetFolder, "*.*", SearchOption.AllDirectories);
                foreach (string filePath in workbookFiles)
                {
                    // Only handle supported Excel formats
                    if (!IsSupportedExcelFile(filePath))
                        continue;

                    Console.WriteLine($"Encrypting \"{filePath}\" ...");

                    // Generate a strong random password
                    string password = GenerateRandomPassword(16); // 16 characters

                    // Encrypt the workbook
                    string encryptedFilePath = EncryptWorkbook(filePath, password);
                    if (string.IsNullOrEmpty(encryptedFilePath))
                        continue; // Skip if encryption failed

                    // Record the encryption metadata
                    var info = new EncryptionInfo
                    {
                        FileName = Path.GetFileName(filePath),
                        EncryptedFilePath = encryptedFilePath,
                        Password = password,
                        TimestampUtc = DateTime.UtcNow
                    };
                    storedInfos.Add(info);

                    // Log the operation (do not log the password)
                    AppendLog($"{DateTime.UtcNow:O} | Encrypted | Source: {filePath} | Destination: {encryptedFilePath}");
                }

                // Persist the updated password container (encrypted)
                SavePasswordContainer(storedInfos);

                Console.WriteLine("Encryption process completed successfully.");
            }
            catch (Exception ex)
            {
                // Log unexpected failures
                AppendLog($"{DateTime.UtcNow:O} | ERROR | {ex.GetType().Name}: {ex.Message}");
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }

        // Determines if a file extension is a supported Excel format for Aspose.Cells
        private static bool IsSupportedExcelFile(string path)
        {
            string ext = Path.GetExtension(path).ToLowerInvariant();
            return ext == ".xlsx" || ext == ".xls" || ext == ".xlsm" || ext == ".ods" || ext == ".csv";
        }

        // Generates a cryptographically strong random password of the given length (in characters)
        private static string GenerateRandomPassword(int length)
        {
            const string allowedChars = "abcdefghijklmnopqrstuvwxyzABCDEFGHIJKLMNOPQRSTUVWXYZ0123456789!@#$%^&*()-_=+[]{}|;:,.<>?";
            byte[] randomBytes = new byte[length];
            using (var rng = RandomNumberGenerator.Create())
            {
                rng.GetBytes(randomBytes);
            }

            var sb = new StringBuilder(length);
            foreach (byte b in randomBytes)
            {
                sb.Append(allowedChars[b % allowedChars.Length]);
            }
            return sb.ToString();
        }

        // Encrypts a workbook file with the supplied password and returns the path of the encrypted file
        private static string EncryptWorkbook(string sourcePath, string password)
        {
            try
            {
                if (!File.Exists(sourcePath))
                    throw new FileNotFoundException("Source workbook not found.", sourcePath);

                // Load the workbook (no password needed for source)
                var loadOptions = new LoadOptions(); // default options
                Workbook wb = new Workbook(sourcePath, loadOptions);

                // Apply password protection (WorkbookSettings.Password encrypts the file)
                wb.Settings.Password = password;

                // Build the destination path (append _encrypted before extension)
                string dir = Path.GetDirectoryName(sourcePath) ?? string.Empty;
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(sourcePath);
                string ext = Path.GetExtension(sourcePath);
                string encryptedFileName = $"{fileNameWithoutExt}_encrypted{ext}";
                string encryptedPath = Path.Combine(dir, encryptedFileName);

                // Save the encrypted workbook
                wb.Save(encryptedPath);

                // Verify encryption succeeded
                Workbook verify = new Workbook(encryptedPath, new LoadOptions { Password = password });
                if (!verify.Settings.IsEncrypted)
                    throw new InvalidOperationException("Failed to verify that the workbook is encrypted.");

                return encryptedPath;
            }
            catch (Exception ex)
            {
                AppendLog($"{DateTime.UtcNow:O} | ERROR | EncryptWorkbook failed for \"{sourcePath}\": {ex.Message}");
                Console.WriteLine($"Error encrypting \"{sourcePath}\": {ex.Message}");
                return string.Empty;
            }
        }

        // Appends a line to the plain text log file (creates it if missing)
        private static void AppendLog(string line)
        {
            try
            {
                File.AppendAllLines(LogFilePath, new[] { line });
            }
            catch
            {
                // Swallow logging errors to avoid recursive failures
            }
        }

        // Loads the encrypted password container and returns the list of records (empty list if none)
        private static List<EncryptionInfo> LoadPasswordContainer()
        {
            if (!File.Exists(PasswordContainerPath))
                return new List<EncryptionInfo>();

            try
            {
                byte[] encryptedData = File.ReadAllBytes(PasswordContainerPath);
                byte[] jsonBytes = DecryptData(encryptedData);
                string json = Encoding.UTF8.GetString(jsonBytes);
                return JsonSerializer.Deserialize<List<EncryptionInfo>>(json) ?? new List<EncryptionInfo>();
            }
            catch (Exception ex)
            {
                AppendLog($"{DateTime.UtcNow:O} | ERROR | Failed to load password container: {ex.Message}");
                // If we cannot read the container, start fresh to avoid corrupt data
                return new List<EncryptionInfo>();
            }
        }

        // Saves the list of password records into the encrypted container file
        private static void SavePasswordContainer(List<EncryptionInfo> infos)
        {
            try
            {
                string json = JsonSerializer.Serialize(infos, new JsonSerializerOptions { WriteIndented = true });
                byte[] jsonBytes = Encoding.UTF8.GetBytes(json);
                byte[] encryptedData = EncryptData(jsonBytes);
                File.WriteAllBytes(PasswordContainerPath, encryptedData);
            }
            catch (Exception ex)
            {
                AppendLog($"{DateTime.UtcNow:O} | ERROR | Failed to save password container: {ex.Message}");
                throw; // Re‑throw because losing password data is critical
            }
        }

        // Encrypts data with AES (CBC) and prefixes the IV
        private static byte[] EncryptData(byte[] plainData)
        {
            using (Aes aes = Aes.Create())
            {
                aes.Key = AesKey;
                aes.GenerateIV();
                using var encryptor = aes.CreateEncryptor();
                byte[] cipher = encryptor.TransformFinalBlock(plainData, 0, plainData.Length);
                // Prepend IV to cipher text
                byte[] result = new byte[aes.IV.Length + cipher.Length];
                Buffer.BlockCopy(aes.IV, 0, result, 0, aes.IV.Length);
                Buffer.BlockCopy(cipher, 0, result, aes.IV.Length, cipher.Length);
                return result;
            }
        }

        // Decrypts data that was encrypted with EncryptData
        private static byte[] DecryptData(byte[] encryptedData)
        {
            using (Aes aes = Aes.Create())
            {
                aes.Key = AesKey;
                // Extract IV (AES block size is 16 bytes)
                byte[] iv = new byte[16];
                Buffer.BlockCopy(encryptedData, 0, iv, 0, iv.Length);
                aes.IV = iv;
                int cipherOffset = iv.Length;
                int cipherLength = encryptedData.Length - iv.Length;
                byte[] cipher = new byte[cipherLength];
                Buffer.BlockCopy(encryptedData, cipherOffset, cipher, 0, cipherLength);
                using var decryptor = aes.CreateDecryptor();
                return decryptor.TransformFinalBlock(cipher, 0, cipher.Length);
            }
        }
    }
}
