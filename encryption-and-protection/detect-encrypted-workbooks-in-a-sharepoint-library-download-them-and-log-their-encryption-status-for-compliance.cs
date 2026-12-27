// Title: Detect password‑protected Excel workbooks in a SharePoint folder and generate a CSV compliance report with Aspose.Cells for .NET
// Common Searches: C# code to scan a SharePoint document library for encrypted Excel files using Aspose.Cells | how to identify password protected workbooks in a local folder with Aspose.Cells .NET | write encryption status of Excel workbooks to CSV in a .NET console application | Aspose.Cells load workbook without password to check if it is encrypted | log encrypted workbook detection results from SharePoint to CSV file
// Tags: encrypted workbook detection Aspose.Cells | SharePoint folder workbook enumeration C# | CSV compliance logging for Excel encryption | password exception handling Aspose.Cells | supported workbook extension filter .NET

using System;
using System.IO;
using System.Collections.Generic;
using System.Security;
using Aspose.Cells;

namespace SharePointWorkbookEncryptionScanner
{
    // The console program recursively scans a specified folder (such as a mapped SharePoint library), filters files with supported workbook extensions, and attempts to open each workbook with Aspose.Cells without supplying a password. If Aspose.Cells throws a CellsException containing the word "password", the workbook is marked as encrypted; other exceptions are recorded as load failures. For every file, the program records the path, name, encryption flag, load status, and any error message, then writes the collection to a CSV file (or displays it on the console) for compliance reporting.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: SharePointWorkbookEncryptionScanner <folderPath> [logCsvPath]");
                return;
            }

            string folderPath = args[0];
            string logCsvPath = args.Length >= 2 ? args[1] : null;

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: Folder \"{folderPath}\" does not exist.");
                return;
            }

            List<LogEntry> logEntries = new List<LogEntry>();

            try
            {
                // Get all files recursively and filter supported workbook formats
                string[] allFiles = Directory.GetFiles(folderPath, "*.*", SearchOption.AllDirectories);
                List<string> workbookFiles = new List<string>();
                foreach (string file in allFiles)
                {
                    if (IsSupportedWorkbook(file))
                        workbookFiles.Add(file);
                }

                Console.WriteLine($"Found {workbookFiles.Count} workbook files in \"{folderPath}\".");

                foreach (string filePath in workbookFiles)
                {
                    string fileName = Path.GetFileName(filePath);
                    Console.WriteLine($"Processing: {fileName}");

                    bool isEncrypted = false;
                    bool loadFailed = false;
                    string errorMessage = null;

                    try
                    {
                        if (!File.Exists(filePath))
                        {
                            loadFailed = true;
                            errorMessage = "File not found.";
                        }
                        else
                        {
                            using (FileStream fs = new FileStream(filePath, FileMode.Open, FileAccess.Read))
                            {
                                // Attempt to load without a password
                                LoadOptions loadOptions = new LoadOptions(); // no password set
                                Workbook wb = new Workbook(fs, loadOptions);
                                // If we reach here, the workbook opened successfully → not encrypted
                                isEncrypted = false;
                            }
                        }
                    }
                    catch (CellsException ex)
                    {
                        // Aspose.Cells throws CellsException when a password is required
                        if (ex.Message != null && ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                        {
                            isEncrypted = true;
                        }
                        else
                        {
                            loadFailed = true;
                            errorMessage = ex.Message;
                        }
                    }
                    catch (Exception ex)
                    {
                        loadFailed = true;
                        errorMessage = ex.Message;
                    }

                    // Record the result
                    logEntries.Add(new LogEntry
                    {
                        FileName = fileName,
                        FileUrl = filePath,
                        IsEncrypted = isEncrypted,
                        LoadFailed = loadFailed,
                        ErrorMessage = errorMessage
                    });

                    // Console output for immediate feedback
                    if (loadFailed)
                    {
                        Console.WriteLine($"  ❌ Load failed: {errorMessage}");
                    }
                    else if (isEncrypted)
                    {
                        Console.WriteLine("  🔒 Encrypted workbook detected.");
                    }
                    else
                    {
                        Console.WriteLine("  ✅ Workbook is not encrypted.");
                    }
                }

                // Write CSV log if requested
                if (!string.IsNullOrWhiteSpace(logCsvPath))
                {
                    WriteCsvLog(logCsvPath, logEntries);
                    Console.WriteLine($"Log written to: {logCsvPath}");
                }
                else
                {
                    // Otherwise, just dump to console
                    Console.WriteLine("\n=== Summary ===");
                    foreach (var entry in logEntries)
                    {
                        Console.WriteLine($"{entry.FileUrl}, Encrypted: {entry.IsEncrypted}, LoadFailed: {entry.LoadFailed}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        private static bool IsSupportedWorkbook(string fileName)
        {
            if (string.IsNullOrEmpty(fileName)) return false;
            string ext = Path.GetExtension(fileName).ToLowerInvariant();
            return ext == ".xlsx" || ext == ".xls" || ext == ".xlsm" ||
                   ext == ".xlsb" || ext == ".ods" || ext == ".csv";
        }

        /// <summary>
        /// Writes the collected log entries to a CSV file.
        /// </summary>
        private static void WriteCsvLog(string path, List<LogEntry> entries)
        {
            try
            {
                using (StreamWriter writer = new StreamWriter(path, false))
                {
                    writer.WriteLine("FileUrl,FileName,IsEncrypted,LoadFailed,ErrorMessage");
                    foreach (var e in entries)
                    {
                        // Escape commas and quotes in error messages
                        string safeError = e.ErrorMessage?.Replace("\"", "\"\"") ?? "";
                        if (safeError.Contains(",") || safeError.Contains("\""))
                        {
                            safeError = $"\"{safeError}\"";
                        }

                        writer.WriteLine($"{e.FileUrl},{e.FileName},{e.IsEncrypted},{e.LoadFailed},{safeError}");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write CSV log: {ex.Message}");
            }
        }

        /// <summary>
        /// Simple DTO for logging each file's status.
        /// </summary>
        private class LogEntry
        {
            public string FileUrl { get; set; }
            public string FileName { get; set; }
            public bool IsEncrypted { get; set; }
            public bool LoadFailed { get; set; }
            public string ErrorMessage { get; set; }
        }
    }
}
