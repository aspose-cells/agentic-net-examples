using System;
using System.IO;
using System.Collections.Generic;
using Aspose.Cells;

namespace ExcelEncryptionScanner
{
    class Program
    {
        /// <summary>
        /// Represents the result for a single file analysis.
        /// </summary>
        private class FileReport
        {
            public string FilePath { get; set; }
            public bool IsEncrypted { get; set; }
            public string StatusMessage { get; set; }
        }

        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExcelEncryptionScanner <directoryPath> [reportFilePath]");
                return;
            }

            string directoryPath = args[0];
            if (!Directory.Exists(directoryPath))
            {
                Console.WriteLine($"Error: Directory does not exist -> {directoryPath}");
                return;
            }

            string reportPath = args.Length > 1
                ? args[1]
                : Path.Combine(Directory.GetCurrentDirectory(), "PasswordStatusReport.csv");

            // Supported Excel extensions (add more if needed)
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb", ".ods", ".csv" };

            List<FileReport> reports = new List<FileReport>();

            Console.WriteLine($"Scanning directory: {directoryPath}");
            foreach (string file in Directory.EnumerateFiles(directoryPath, "*.*", SearchOption.AllDirectories))
            {
                if (Array.IndexOf(extensions, Path.GetExtension(file).ToLowerInvariant()) < 0)
                    continue; // skip non‑Excel files

                var report = new FileReport { FilePath = file };
                try
                {
                    // Load without providing a password. Aspose.Cells will still load the workbook
                    // but Settings.IsEncrypted will indicate whether a password is required.
                    LoadOptions loadOptions = new LoadOptions(); // no password set
                    Workbook workbook = new Workbook(file, loadOptions);

                    // Determine encryption status
                    report.IsEncrypted = workbook.Settings.IsEncrypted;
                    report.StatusMessage = report.IsEncrypted
                        ? "Encrypted (password required to open)"
                        : "Not encrypted";
                }
                catch (Exception ex)
                {
                    // If loading fails (e.g., corrupted file), capture the error.
                    report.IsEncrypted = false;
                    report.StatusMessage = $"Error loading file: {ex.Message}";
                }

                reports.Add(report);
                Console.WriteLine($"{report.FilePath} => {report.StatusMessage}");
            }

            // Write CSV report
            try
            {
                using (var writer = new StreamWriter(reportPath, false, System.Text.Encoding.UTF8))
                {
                    writer.WriteLine("FilePath,IsEncrypted,StatusMessage");
                    foreach (var r in reports)
                    {
                        // Escape double quotes in the path/message
                        string escapedPath = $"\"{r.FilePath.Replace("\"", "\"\"")}\"";
                        string escapedMessage = $"\"{r.StatusMessage.Replace("\"", "\"\"")}\"";
                        writer.WriteLine($"{escapedPath},{r.IsEncrypted},{escapedMessage}");
                    }
                }

                Console.WriteLine($"Report written to: {reportPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to write report: {ex.Message}");
            }
        }
    }
}