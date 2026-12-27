using System;
using System.IO;
using System.Threading;
using Aspose.Cells;
using Aspose.Cells.Saving;

class Program
{
    // Folder to monitor – change as needed or pass as first argument
    private static string _watchFolder = @"C:\Temp\Workbooks";

    static void Main(string[] args)
    {
        // Allow overriding the folder from command line
        if (args.Length > 0 && Directory.Exists(args[0]))
        {
            _watchFolder = args[0];
        }

        if (!Directory.Exists(_watchFolder))
        {
            Console.WriteLine($"Error: Folder \"{_watchFolder}\" does not exist.");
            return;
        }

        Console.WriteLine($"Monitoring folder: {_watchFolder}");
        Console.WriteLine("Press 'q' then ENTER to quit.");

        using (var watcher = new FileSystemWatcher())
        {
            watcher.Path = _watchFolder;
            watcher.Filter = "*.*"; // watch all files, we'll filter by extension later
            watcher.IncludeSubdirectories = false;
            watcher.NotifyFilter = NotifyFilters.FileName | NotifyFilters.CreationTime;

            watcher.Created += OnCreated;
            watcher.EnableRaisingEvents = true;

            // Keep the application alive until the user quits
            while (true)
            {
                var line = Console.ReadLine();
                if (line != null && line.Trim().Equals("q", StringComparison.OrdinalIgnoreCase))
                    break;
            }
        }
    }

    private static void OnCreated(object sender, FileSystemEventArgs e)
    {
        // Accept only Excel workbook extensions
        string ext = Path.GetExtension(e.FullPath).ToLowerInvariant();
        if (ext != ".xlsx" && ext != ".xls" && ext != ".xlsm" && ext != ".xlsb")
            return;

        // Ensure the file actually exists before attempting to open it
        if (!File.Exists(e.FullPath))
            return;

        // The file may still be locked by the creating process – retry a few times
        const int maxAttempts = 5;
        int attempt = 0;
        while (attempt < maxAttempts)
        {
            try
            {
                // Load the workbook
                var workbook = new Workbook(e.FullPath);

                // Generate a timestamped password (e.g., 20231223104530)
                string password = DateTime.Now.ToString("yyyyMMddHHmmss");

                // Apply password protection (encrypt the workbook)
                workbook.Settings.Password = password;

                // Save the workbook back, preserving its original format
                workbook.Save(e.FullPath, SaveFormat.Xlsx);

                Console.WriteLine($"Encrypted \"{Path.GetFileName(e.FullPath)}\" with password: {password}");
                break; // success – exit retry loop
            }
            catch (IOException ioEx)
            {
                // File might still be in use – wait and retry
                attempt++;
                Thread.Sleep(500);
                if (attempt == maxAttempts)
                {
                    Console.WriteLine($"Failed to process \"{e.Name}\" after {maxAttempts} attempts. IOException: {ioEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error encrypting \"{e.Name}\": {ex.Message}");
                break; // non‑IO errors are not retryable
            }
        }
    }
}