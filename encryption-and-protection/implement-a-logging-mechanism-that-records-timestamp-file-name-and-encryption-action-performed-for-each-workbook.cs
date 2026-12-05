// Title: Log timestamped encryption actions for Excel workbooks with Aspose.Cells in C#
// Common Searches: how to create a thread‑safe logger for Aspose.Cells workbook encryption in C# | C# batch encrypt Excel files using Aspose.Cells and write detailed log entries | record encryption type, key length and file name when saving encrypted workbooks with Aspose.Cells | log errors and skipped files during bulk Excel encryption using Aspose.Cells | save encryption audit log to a custom path while processing .xlsx and .xls files in .NET
// Tags: Aspose.Cells encryption audit logging | synchronized file logger .NET | batch Excel encryption with Aspose.Cells | log encryption metadata type key length Aspose.Cells | auto-detect SaveFormat for encrypted workbooks

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsEncryptionLogger
{
    // The example defines a thread‑safe Logger that appends UTC timestamps to a log file, then scans an input folder for supported Excel formats, encrypts each workbook with a password, selected EncryptionType, and key length using Aspose.Cells, saves the result in the appropriate format, and records successful encryptions, errors, and skipped files in the log.
    internal sealed class Logger
    {
        private readonly string _logFilePath;
        private readonly object _syncRoot = new object();

        public Logger(string logFilePath)
        {
            _logFilePath = logFilePath ?? throw new ArgumentNullException(nameof(logFilePath));

            // Ensure the directory exists only if a directory part is present
            string directory = Path.GetDirectoryName(_logFilePath);
            if (!string.IsNullOrEmpty(directory))
            {
                Directory.CreateDirectory(directory);
            }
        }

        public void Log(string message)
        {
            if (message == null) return;
            string line = $"{DateTime.UtcNow:O} {message}{Environment.NewLine}";
            lock (_syncRoot)
            {
                File.AppendAllText(_logFilePath, line);
            }
        }
    }

    internal class Program
    {
        private static SaveFormat GetSaveFormat(string extension)
        {
            switch (extension.ToLowerInvariant())
            {
                case ".xls":
                    return SaveFormat.Excel97To2003;
                case ".xlsx":
                    return SaveFormat.Xlsx;
                case ".xlsm":
                    return SaveFormat.Xlsm;
                case ".xlsb":
                    return SaveFormat.Xlsb;
                case ".csv":
                    return SaveFormat.Csv;
                case ".ods":
                    return SaveFormat.ODS;
                default:
                    // Default to Xlsx if unknown
                    return SaveFormat.Xlsx;
            }
        }

        /// <summary>
        /// Performs encryption on a workbook and logs the operation.
        /// </summary>
        private static void EncryptWorkbook(string sourcePath, string destinationPath, string password,
                                            EncryptionType encryptionType, int keyLength, Logger logger)
        {
            try
            {
                if (!File.Exists(sourcePath))
                {
                    logger.Log($"ERROR | Source file not found: \"{Path.GetFileName(sourcePath)}\"");
                    return;
                }

                // Load the workbook from the source file
                Workbook workbook = new Workbook(sourcePath);

                // Apply password protection
                workbook.Settings.Password = password;

                // Apply encryption options
                workbook.SetEncryptionOptions(encryptionType, keyLength);

                // Determine the correct save format from the destination extension
                SaveFormat format = GetSaveFormat(Path.GetExtension(destinationPath));

                // Ensure the output directory exists
                string outDir = Path.GetDirectoryName(destinationPath);
                if (!string.IsNullOrEmpty(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                // Save the encrypted workbook
                workbook.Save(destinationPath, format);

                // Log successful encryption
                logger.Log($"ENCRYPTED | File: \"{Path.GetFileName(sourcePath)}\" | Destination: \"{Path.GetFileName(destinationPath)}\" | Type: {encryptionType} | KeyLength: {keyLength} bits");
            }
            catch (Exception ex)
            {
                // Log any failure – do not hide the error
                logger.Log($"ERROR | File: \"{Path.GetFileName(sourcePath)}\" | Message: {ex.Message}");
            }
        }

        private static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // Configuration – can be overridden via command‑line arguments
            // -----------------------------------------------------------------
            string inputFolder = args.Length > 0 ? args[0] : "InputWorkbooks";
            string outputFolder = args.Length > 1 ? args[1] : "EncryptedWorkbooks";
            string logFilePath = args.Length > 2 ? args[2] : "encryption_log.txt";

            // Encryption settings (hard‑coded for this example)
            const string password = "StrongPassword123!";
            const EncryptionType encryptionType = EncryptionType.StrongCryptographicProvider;
            const int keyLength = 128; // bits

            // Initialise logger
            Logger logger = new Logger(logFilePath);
            logger.Log("=== Encryption Run Started ===");
            logger.Log($"Input Folder: \"{Path.GetFullPath(inputFolder)}\"");
            logger.Log($"Output Folder: \"{Path.GetFullPath(outputFolder)}\"");

            // Ensure folders exist
            Directory.CreateDirectory(inputFolder);
            Directory.CreateDirectory(outputFolder);

            // Supported workbook extensions
            string[] supportedExtensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".csv", ".ods" };

            // Enumerate files
            string[] files = Directory.GetFiles(inputFolder);
            if (files.Length == 0)
            {
                logger.Log("No files found in the input folder.");
                Console.WriteLine("No files to process. Press any key to exit.");
                Console.ReadKey();
                return;
            }

            foreach (string filePath in files)
            {
                string ext = Path.GetExtension(filePath);
                if (Array.IndexOf(supportedExtensions, ext, 0, supportedExtensions.Length) < 0)
                {
                    logger.Log($"SKIPPED | Unsupported file type: \"{Path.GetFileName(filePath)}\"");
                    continue;
                }

                string destFileName = Path.GetFileNameWithoutExtension(filePath) + "_encrypted" + ext;
                string destPath = Path.Combine(outputFolder, destFileName);

                EncryptWorkbook(filePath, destPath, password, encryptionType, keyLength, logger);
            }

            logger.Log("=== Encryption Run Completed ===");
            Console.WriteLine($"Processing complete. Log written to \"{Path.GetFullPath(logFilePath)}\".");
        }
    }
}
