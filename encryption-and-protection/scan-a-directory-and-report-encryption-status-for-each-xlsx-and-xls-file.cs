using System;
using System.IO;
using Aspose.Cells;

namespace EncryptionScanner
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the directory to scan
            string directoryPath;
            if (args.Length > 0)
            {
                directoryPath = args[0];
            }
            else
            {
                Console.Write("Enter the full path of the directory to scan: ");
                directoryPath = Console.ReadLine()?.Trim('"');
            }

            if (string.IsNullOrWhiteSpace(directoryPath) || !Directory.Exists(directoryPath))
            {
                Console.WriteLine("The specified directory does not exist.");
                return;
            }

            Console.WriteLine($"Scanning directory: {directoryPath}");
            Console.WriteLine();

            // Get all .xls and .xlsx files (case‑insensitive)
            string[] files = Directory.GetFiles(directoryPath, "*.*", SearchOption.TopDirectoryOnly);
            foreach (string file in files)
            {
                string extension = Path.GetExtension(file);
                if (!string.Equals(extension, ".xls", StringComparison.OrdinalIgnoreCase) &&
                    !string.Equals(extension, ".xlsx", StringComparison.OrdinalIgnoreCase))
                {
                    continue; // Skip non‑Excel files
                }

                try
                {
                    EncryptionStatus status = GetEncryptionStatus(file);
                    Console.WriteLine($"{Path.GetFileName(file)} : {status}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"{Path.GetFileName(file)} : Error – {ex.Message}");
                }
            }

            Console.WriteLine();
            Console.WriteLine("Scanning completed. Press any key to exit.");
            Console.ReadKey();
        }

        /// <summary>
        /// Determines whether the workbook at <paramref name="filePath"/> is encrypted.
        /// </summary>
        /// <param name="filePath">Full path to the Excel file.</param>
        /// <returns>An <see cref="EncryptionStatus"/> value describing the result.</returns>
        private static EncryptionStatus GetEncryptionStatus(string filePath)
        {
            // Attempt to load the workbook without providing a password.
            // If the file is password‑protected, Aspose.Cells throws a CellsException
            // whose message contains the word "password".
            try
            {
                // LoadOptions without a password – this will succeed only for unencrypted files.
                var loadOptions = new LoadOptions(); // default options
                using (var workbook = new Workbook(filePath, loadOptions))
                {
                    // If we reach this point, the file opened successfully and is not encrypted.
                    return EncryptionStatus.NotEncrypted;
                }
            }
            catch (CellsException ex)
            {
                // Aspose.Cells uses CellsException for many error conditions.
                // Check the message to see if it indicates password protection.
                if (ex.Message != null &&
                    (ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0 ||
                     ex.Message.IndexOf("protected", StringComparison.OrdinalIgnoreCase) >= 0))
                {
                    return EncryptionStatus.Encrypted;
                }

                // If the exception is unrelated to encryption, treat it as an error.
                return EncryptionStatus.UnknownError;
            }
            catch (Exception)
            {
                // Any other exception is considered an unknown error for this file.
                return EncryptionStatus.UnknownError;
            }
        }

        /// <summary>
        /// Simple enumeration to represent the encryption detection result.
        /// </summary>
        private enum EncryptionStatus
        {
            NotEncrypted,
            Encrypted,
            UnknownError
        }
    }
}