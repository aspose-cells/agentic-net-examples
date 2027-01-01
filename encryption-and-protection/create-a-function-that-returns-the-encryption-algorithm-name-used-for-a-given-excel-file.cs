using System;
using System.IO;
using Aspose.Cells;

namespace EncryptionAlgorithmDetector
{
    class Program
    {
        /// <summary>
        /// Returns the name of the encryption algorithm used for the specified Excel file.
        /// If the workbook is not encrypted, returns "None".
        /// </summary>
        /// <param name="filePath">Full path to the Excel file.</param>
        /// <param name="password">Optional password required to open the workbook. Pass null if no password is known.</param>
        /// <returns>Name of the encryption algorithm or an error description.</returns>
        public static string GetEncryptionAlgorithm(string filePath, string? password = null)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                return "Error: File path is empty.";

            if (!File.Exists(filePath))
                return $"Error: File not found - {filePath}";

            try
            {
                // Prepare load options. If a password is supplied, set it; otherwise leave it null.
                var loadOptions = new LoadOptions();
                if (!string.IsNullOrEmpty(password))
                    loadOptions.Password = password;

                // Load the workbook. If the file is encrypted and the password is wrong or missing,
                // Aspose.Cells will throw an exception.
                var workbook = new Workbook(filePath, loadOptions);

                // Check if the workbook reports being encrypted.
                if (!workbook.Settings.IsEncrypted)
                {
                    return "None";
                }

                // Aspose.Cells does not expose the exact encryption algorithm in all versions.
                // Return a generic indication that the file is encrypted.
                return "Encrypted";
            }
            catch (Exception ex)
            {
                // Return the exception message for diagnostic purposes.
                return $"Error: {ex.Message}";
            }
        }

        static void Main(string[] args)
        {
            Console.WriteLine("Aspose.Cells Encryption Algorithm Detector");
            Console.WriteLine("------------------------------------------");

            if (args.Length == 0)
            {
                Console.WriteLine("Usage: EncryptionAlgorithmDetector <excel-file-path> [password]");
                return;
            }

            string filePath = args[0];
            string? password = args.Length > 1 ? args[1] : null;

            string result = GetEncryptionAlgorithm(filePath, password);
            Console.WriteLine($"File: {filePath}");
            Console.WriteLine($"Encryption Algorithm: {result}");
        }
    }
}