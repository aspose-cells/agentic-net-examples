using System;
using System.IO;
using System.Threading;
using Aspose.Cells;

namespace ExcelFolderEncryptor
{
    class Program
    {
        // Path to monitor – change as needed
        private static readonly string FolderToWatch = @"C:\WatchedFolder";

        // Password to use for encryption – change as needed or retrieve from secure store
        private const string EncryptionPassword = "StrongPassword123";

        // Log file path
        private static readonly string LogFilePath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "encryption_log.txt");

        static void Main(string[] args)
        {
            // Ensure the folder exists
            if (!Directory.Exists(FolderToWatch))
            {
                Console.WriteLine($"The folder \"{FolderToWatch}\" does not exist.");
                return;
            }

            // Initialize FileSystemWatcher
            using (FileSystemWatcher watcher = new FileSystemWatcher())
            {
                watcher.Path = FolderToWatch;
                watcher.Filter = "*.*"; // We'll filter extensions in code
                watcher.Created += OnCreated;
                watcher.Renamed += OnRenamed;
                watcher.IncludeSubdirectories = false;
                watcher.EnableRaisingEvents = true;

                Log($"Started monitoring folder: {FolderToWatch}");
                Console.WriteLine("Press ENTER to exit.");
                Console.ReadLine(); // Keep the application running
            }
        }

        private static void OnCreated(object sender, FileSystemEventArgs e)
        {
            // Small delay to allow the file to be fully written
            Thread.Sleep(500);
            ProcessIfExcel(e.FullPath);
        }

        private static void OnRenamed(object sender, RenamedEventArgs e)
        {
            // Small delay to allow the file to be fully written
            Thread.Sleep(500);
            ProcessIfExcel(e.FullPath);
        }

        private static void ProcessIfExcel(string filePath)
        {
            string extension = Path.GetExtension(filePath).ToLowerInvariant();
            if (extension == ".xlsx" || extension == ".xls" || extension == ".xlsm" || extension == ".xlsb")
            {
                try
                {
                    // Ensure the file is accessible (not locked)
                    WaitForFileAccess(filePath);

                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Set encryption password
                    workbook.Settings.Password = EncryptionPassword;

                    // Set encryption options (Strong Cryptographic Provider, 128-bit key)
                    workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

                    // Overwrite the original file with the encrypted version
                    workbook.Save(filePath, SaveFormat.Xlsx);

                    Log($"SUCCESS: Encrypted file \"{filePath}\" at {DateTime.Now:yyyy-MM-dd HH:mm:ss}");
                }
                catch (Exception ex)
                {
                    Log($"ERROR: Failed to encrypt \"{filePath}\". Exception: {ex.Message}");
                }
            }
            else
            {
                Log($"IGNORED: File \"{filePath}\" is not an Excel file.");
            }
        }

        // Wait until the file can be opened for reading/writing
        private static void WaitForFileAccess(string filePath, int timeoutMs = 10000)
        {
            DateTime start = DateTime.Now;
            while (true)
            {
                try
                {
                    using (FileStream stream = File.Open(filePath, FileMode.Open, FileAccess.ReadWrite, FileShare.None))
                    {
                        // If we got here, the file is accessible
                        break;
                    }
                }
                catch (IOException)
                {
                    if ((DateTime.Now - start).TotalMilliseconds > timeoutMs)
                    {
                        throw new IOException($"Timeout waiting for file \"{filePath}\" to become accessible.");
                    }
                    Thread.Sleep(200);
                }
            }
        }

        // Simple thread‑safe logger that appends to a text file
        private static readonly object LogLock = new object();
        private static void Log(string message)
        {
            lock (LogLock)
            {
                try
                {
                    File.AppendAllText(LogFilePath, $"{DateTime.Now:yyyy-MM-dd HH:mm:ss} - {message}{Environment.NewLine}");
                }
                catch
                {
                    // If logging fails, write to console as a fallback
                    Console.WriteLine($"Logging failed: {message}");
                }
            }
        }
    }
}