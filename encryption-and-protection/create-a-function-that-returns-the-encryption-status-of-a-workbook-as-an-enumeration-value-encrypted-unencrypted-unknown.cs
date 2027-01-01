// Title: Determine Excel workbook encryption status (Encrypted, Unencrypted, Unknown) with Aspose.Cells for .NET
// Common Searches: how to programmatically check if an Excel workbook is encrypted using Aspose.Cells in C# | C# method to return encryption state of a spreadsheet file with Aspose.Cells | detect if an Excel file requires a password before loading with Aspose.Cells .NET | example of GetEncryptionStatus function for password‑protected workbooks in Aspose.Cells | determine unknown encryption status of an Excel workbook using Aspose.Cells API
// Tags: Aspose.Cells workbook encryption status | C# detect password‑protected Excel file | Workbook.Settings.IsEncrypted property usage | LoadOptions password handling Aspose.Cells | EncryptionStatus enum implementation

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookEncryptionStatusDemo
{
    public enum EncryptionStatus
    {
        Encrypted,
        Unencrypted,
        Unknown
    }

    // The GetEncryptionStatus method validates the file path, attempts to load the workbook without a password, checks Workbook.Settings.IsEncrypted, and if needed retries with a supplied password using LoadOptions. It returns an EncryptionStatus enum value—Encrypted, Unencrypted, or Unknown—indicating whether the Excel workbook is encrypted, not encrypted, or its encryption state cannot be determined.
    public static class WorkbookHelper
    {
        /// <summary>
        /// Determines the encryption status of an Excel workbook.
        /// </summary>
        /// <param name="filePath">Full path to the workbook file.</param>
        /// <param name="password">
        /// Optional password that may be required to open the workbook.
        /// If null or empty, the method will first try to open the file without a password.
        /// </param>
        /// <returns>
        /// <see cref="EncryptionStatus.Encrypted"/> if the workbook requires a password,
        /// <see cref="EncryptionStatus.Unencrypted"/> if it opens without a password,
        /// or <see cref="EncryptionStatus.Unknown"/> if the status cannot be determined.
        /// </returns>
        public static EncryptionStatus GetEncryptionStatus(string filePath, string password = null)
        {
            if (string.IsNullOrWhiteSpace(filePath))
                throw new ArgumentException("File path must be a non‑empty string.", nameof(filePath));

            if (!File.Exists(filePath))
                throw new FileNotFoundException("Workbook file not found.", filePath);

            // 1. Try to load without a password.
            try
            {
                var wb = new Workbook(filePath);
                bool isEncrypted = wb.Settings.IsEncrypted;
                wb.Dispose();

                // If the workbook loads, IsEncrypted will be false for a normal file.
                // Some encrypted files can be opened with an empty password; treat them as Encrypted.
                return isEncrypted ? EncryptionStatus.Encrypted : EncryptionStatus.Unencrypted;
            }
            catch (Exception ex)
            {
                // Aspose.Cells throws a generic exception when a password is required.
                // Look for typical keywords in the message.
                string msg = ex.Message?.ToLowerInvariant() ?? string.Empty;
                bool likelyPasswordRequired = msg.Contains("password") || msg.Contains("encrypted") || msg.Contains("protected");
                if (!likelyPasswordRequired)
                {
                    // The failure is unrelated to encryption (e.g., corrupted file).
                    return EncryptionStatus.Unknown;
                }
            }

            // 2. If a password was supplied, attempt to open with it.
            if (!string.IsNullOrEmpty(password))
            {
                try
                {
                    var loadOptions = new LoadOptions { Password = password };
                    var wb = new Workbook(filePath, loadOptions);
                    bool isEncrypted = wb.Settings.IsEncrypted;
                    wb.Dispose();

                    // Successful load with a password means the file is encrypted.
                    return isEncrypted ? EncryptionStatus.Encrypted : EncryptionStatus.Unencrypted;
                }
                catch (Exception ex)
                {
                    // If loading still fails, we cannot determine the status reliably.
                    string msg = ex.Message?.ToLowerInvariant() ?? string.Empty;
                    if (msg.Contains("password") || msg.Contains("encrypted"))
                        return EncryptionStatus.Encrypted;
                    return EncryptionStatus.Unknown;
                }
            }

            // No password supplied and initial load failed – assume encrypted but password unknown.
            return EncryptionStatus.Encrypted;
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            Console.WriteLine("=== Aspose.Cells Workbook Encryption Status Checker ===");

            if (args.Length == 0)
            {
                Console.WriteLine("Usage: Program.exe <WorkbookPath> [Password]");
                return;
            }

            string workbookPath = args[0];
            string password = args.Length > 1 ? args[1] : null;

            try
            {
                EncryptionStatus status = WorkbookHelper.GetEncryptionStatus(workbookPath, password);
                Console.WriteLine($"Workbook: {Path.GetFileName(workbookPath)}");
                Console.WriteLine($"Encryption status: {status}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error while checking encryption status: {ex.Message}");
            }
        }
    }
}
