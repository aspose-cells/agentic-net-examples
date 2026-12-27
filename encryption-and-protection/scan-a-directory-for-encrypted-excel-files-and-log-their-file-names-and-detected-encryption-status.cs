using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace ExcelEncryptionScanner
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the directory to scan
            string targetDirectory = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(targetDirectory))
            {
                Console.WriteLine($"Error: The directory \"{targetDirectory}\" does not exist.");
                return;
            }

            // Prepare a list of Excel‑related extensions to examine
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods" };

            // Prepare the log file
            string logFilePath = Path.Combine(targetDirectory, "EncryptionReport.txt");
            using (StreamWriter logWriter = new StreamWriter(logFilePath, false))
            {
                logWriter.WriteLine($"Encryption scan started at {DateTime.Now}");
                logWriter.WriteLine($"Target directory: {targetDirectory}");
                logWriter.WriteLine();

                // Enumerate files recursively
                IEnumerable<string> files = Directory.EnumerateFiles(targetDirectory, "*.*", SearchOption.AllDirectories);
                foreach (string filePath in files)
                {
                    if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                        continue; // Skip non‑Excel files

                    bool isEncrypted = false;
                    bool loadFailed = false;
                    string statusMessage = string.Empty;

                    try
                    {
                        // Attempt to load the workbook without providing a password
                        // If the file is encrypted, Aspose.Cells will still create the Workbook object,
                        // but Settings.IsEncrypted will be true.
                        using (Workbook workbook = new Workbook(filePath))
                        {
                            isEncrypted = workbook.Settings.IsEncrypted;
                            statusMessage = isEncrypted ? "Encrypted (no password supplied)" : "Not encrypted";
                        }
                    }
                    catch (CellsException ex)
                    {
                        // Aspose.Cells throws a CellsException when a password is required but not supplied.
                        // The exception message typically contains "Password" or "Password is required".
                        if (ex.Message.IndexOf("Password", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            isEncrypted = true;
                            loadFailed = true;
                            statusMessage = "Encrypted (password required)";
                        }
                        else
                        {
                            // Unexpected error – report it and continue
                            statusMessage = $"Error loading file: {ex.Message}";
                        }
                    }
                    catch (Exception ex)
                    {
                        // Any other unexpected exception
                        statusMessage = $"Unexpected error: {ex.Message}";
                    }

                    // Log to console
                    Console.WriteLine($"{filePath} - {statusMessage}");

                    // Log to file
                    logWriter.WriteLine($"{filePath} - {statusMessage}");
                }

                logWriter.WriteLine();
                logWriter.WriteLine($"Encryption scan completed at {DateTime.Now}");
            }

            Console.WriteLine($"Report written to: {logFilePath}");
        }
    }
}