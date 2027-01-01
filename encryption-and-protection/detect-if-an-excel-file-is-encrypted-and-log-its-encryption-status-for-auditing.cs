// Title: Check if an Excel workbook is password‑protected and log the result using Aspose.Cells for .NET
// Common Searches: how to determine if an Excel file is password protected with Aspose.Cells in C# | C# code to audit encryption status of an Excel workbook using Aspose.Cells | detect encrypted Excel workbook without opening it using Aspose.Cells LoadOptions | log Excel file encryption check results to a file in .NET | handle CellsException to identify missing or incorrect password for Excel files
// Tags: Aspose.Cells workbook encryption detection | LoadOptions password verification Aspose.Cells | Workbook.Settings.IsEncrypted property | C# audit logging of Excel encryption status | CellsException handling for protected Excel files | timestamped audit log for Excel file security

using System;
using System.IO;
using Aspose.Cells;

namespace ExcelEncryptionAudit
{
    // A C# console utility that receives an Excel file path and optional password, uses Aspose.Cells LoadOptions to attempt loading the workbook, checks Workbook.Settings.IsEncrypted and catches CellsException messages to infer encryption, then writes a timestamped audit entry with encryption status, load success, and masked password to both the console and an audit.log file.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExcelEncryptionAudit.exe <excelFilePath> [password]");
                return;
            }

            string filePath = args[0];
            string password = args.Length > 1 ? args[1] : null;

            if (!File.Exists(filePath))
            {
                Console.WriteLine($"Error: File not found - {filePath}");
                return;
            }

            try
            {
                bool isEncrypted = DetectEncryption(filePath, password, out bool loadedSuccessfully);
                LogResult(filePath, isEncrypted, password, loadedSuccessfully);
                Console.WriteLine($"File: {filePath}");
                Console.WriteLine($"Encrypted: {isEncrypted}");
                Console.WriteLine($"Loaded Successfully: {loadedSuccessfully}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error while processing '{filePath}': {ex.Message}");
                LogError(filePath, ex);
            }
        }

        /// <summary>
        /// Determines whether the workbook is encrypted.
        /// </summary>
        /// <param name="path">Path to the Excel file.</param>
        /// <param name="password">Optional password to try opening the file.</param>
        /// <param name="loaded">Outputs whether the workbook was loaded without fatal errors.</param>
        /// <returns>True if the workbook is encrypted; otherwise false.</returns>
        private static bool DetectEncryption(string path, string password, out bool loaded)
        {
            loaded = false;

            try
            {
                // Prepare load options – include password only if supplied.
                LoadOptions loadOptions = new LoadOptions();
                if (!string.IsNullOrEmpty(password))
                {
                    loadOptions.Password = password;
                }

                // Attempt to load the workbook.
                Workbook workbook = new Workbook(path, loadOptions);
                loaded = true;

                // The Settings.IsEncrypted property tells us if a password is required to open the file.
                // When we successfully opened the file with a password, this will be true.
                return workbook.Settings.IsEncrypted;
            }
            catch (CellsException ex)
            {
                // Aspose.Cells throws a CellsException when a password is required but not supplied
                // or when the supplied password is incorrect.
                // The exact error code may vary across versions; we fall back to message inspection.
                string msg = ex.Message?.ToLowerInvariant() ?? string.Empty;
                if (msg.Contains("password") || msg.Contains("protected") || msg.Contains("encrypted"))
                {
                    // The file is encrypted (or password‑protected).
                    return true;
                }

                // Re‑throw any other unexpected CellsException.
                throw;
            }
        }

        /// <summary>
        /// Writes an audit entry to the console and to a persistent log file.
        /// </summary>
        private static void LogResult(string filePath, bool isEncrypted, string password, bool loaded)
        {
            string timeStamp = DateTime.UtcNow.ToString("o");
            string maskedPassword = string.IsNullOrEmpty(password) ? "(none)" : new string('*', password.Length);
            string logEntry = $"{timeStamp} | File: {filePath} | Encrypted: {isEncrypted} | Loaded: {loaded} | PasswordUsed: {maskedPassword}";

            Console.WriteLine(logEntry);
            AppendToLogFile(logEntry);
        }

        /// <summary>
        /// Logs unexpected errors.
        /// </summary>
        private static void LogError(string filePath, Exception ex)
        {
            string timeStamp = DateTime.UtcNow.ToString("o");
            string logEntry = $"{timeStamp} | File: {filePath} | ERROR: {ex.GetType().Name} - {ex.Message}";
            AppendToLogFile(logEntry);
        }

        /// <summary>
        /// Appends a line to the audit log file located next to the executable.
        /// </summary>
        private static void AppendToLogFile(string line)
        {
            try
            {
                string logFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "audit.log");
                File.AppendAllText(logFilePath, line + Environment.NewLine);
            }
            catch
            {
                // If logging fails we deliberately ignore it to avoid masking the original result.
            }
        }
    }
}
