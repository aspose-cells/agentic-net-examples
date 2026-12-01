// Title: Create a C# Windows service that watches a folder and converts incoming Excel workbooks to HTML using Aspose.Cells
// Common Searches: c# windows service file system watcher convert xlsx to html with aspose.cells | how to monitor a directory for new Excel files and export them to html in .net | aspnet cells htmlsaveoptions example for background conversion service | wait for file to be fully written before processing with filewatcher c# | generate unique html filenames when converting multiple Excel files in a service
// Tags: file system watcher excel to html conversion | Aspose.Cells HtmlSaveOptions configuration | windows service workbook export html | unique html filename handling c# | ensure file ready before processing | export active worksheet only html

using System;
using System.IO;
using System.Threading;
using System.Drawing.Imaging;
using Aspose.Cells;

namespace ExcelToHtmlWindowsService
{
    // Simple service class without inheriting from ServiceBase.
    // The example implements a lightweight Windows service (or console mode for debugging) that uses a FileSystemWatcher to detect newly created or renamed Excel files in a specified input folder. Detected files are queued to a thread pool, validated for supported extensions, and processed only after the file is fully written. The service loads each workbook with Aspose.Cells, configures HtmlSaveOptions (HTML5, active worksheet only, gridlines, Base64 images, UTF‑8 encoding), and saves the result as a uniquely named HTML file in an output folder. Logging captures start/stop events, processing steps, and errors.
    public class ExcelToHtmlService
    {
        private FileSystemWatcher? _watcher;
        private readonly string _inputFolder = @"C:\ExcelWatch\Input";
        private readonly string _outputFolder = @"C:\ExcelWatch\Output";

        public ExcelToHtmlService()
        {
            // Constructor kept for possible future extensions.
        }

        public void OnStart(string[] args)
        {
            try
            {
                EnsureDirectoriesExist();

                LogInfo("Service starting. Monitoring folder: " + _inputFolder);

                _watcher = new FileSystemWatcher
                {
                    Path = _inputFolder,
                    Filter = "*.*",
                    NotifyFilter = NotifyFilters.FileName | NotifyFilters.CreationTime,
                    IncludeSubdirectories = false,
                    EnableRaisingEvents = true
                };

                _watcher.Created += OnCreated;
                _watcher.Renamed += OnRenamed;
                _watcher.Error += OnWatcherError;
            }
            catch (Exception ex)
            {
                LogError("OnStart failed: " + ex.Message);
            }
        }

        public void OnStop()
        {
            try
            {
                LogInfo("Service stopping.");
                if (_watcher != null)
                {
                    _watcher.EnableRaisingEvents = false;
                    _watcher.Created -= OnCreated;
                    _watcher.Renamed -= OnRenamed;
                    _watcher.Error -= OnWatcherError;
                    _watcher.Dispose();
                    _watcher = null;
                }
            }
            catch (Exception ex)
            {
                LogError("OnStop failed: " + ex.Message);
            }
        }

        private void OnCreated(object sender, FileSystemEventArgs e)
        {
            ThreadPool.QueueUserWorkItem(state => ProcessFile(e.FullPath));
        }

        private void OnRenamed(object sender, RenamedEventArgs e)
        {
            ThreadPool.QueueUserWorkItem(state => ProcessFile(e.FullPath));
        }

        private void OnWatcherError(object sender, ErrorEventArgs e)
        {
            LogError("FileSystemWatcher error: " + e.GetException().Message);
        }

        private void ProcessFile(string filePath)
        {
            try
            {
                // Validate extension
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                if (ext != ".xls" && ext != ".xlsx" && ext != ".xlsm" && ext != ".xlsb")
                {
                    LogInfo($"Ignored non‑Excel file: {filePath}");
                    return;
                }

                // Wait until the file is accessible and fully written
                if (!WaitForFileReady(filePath, TimeSpan.FromSeconds(30)))
                {
                    LogError($"File not ready for processing within timeout: {filePath}");
                    return;
                }

                // Ensure the file still exists before loading
                if (!File.Exists(filePath))
                {
                    LogError($"File disappeared before processing could start: {filePath}");
                    return;
                }

                LogInfo($"Processing file: {filePath}");

                // Load workbook safely
                Workbook workbook;
                try
                {
                    workbook = new Workbook(filePath);
                }
                catch (Exception loadEx)
                {
                    LogError($"Failed to load workbook '{filePath}': {loadEx.Message}");
                    return;
                }

                // Configure HTML save options (only properties available in current Aspose.Cells version)
                HtmlSaveOptions saveOptions = new HtmlSaveOptions
                {
                    ExportActiveWorksheetOnly = true,
                    ExportImagesAsBase64 = true,
                    ExportGridLines = true,
                    HtmlVersion = HtmlVersion.Html5,
                    Encoding = System.Text.Encoding.UTF8
                };

                // Determine output file name
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(filePath);
                string outputFilePath = Path.Combine(_outputFolder, fileNameWithoutExt + ".html");

                // Ensure unique name if file already exists
                outputFilePath = GetUniqueFilePath(outputFilePath);

                // Save as HTML
                try
                {
                    workbook.Save(outputFilePath, saveOptions);
                    LogInfo($"Successfully converted to HTML: {outputFilePath}");
                }
                catch (Exception saveEx)
                {
                    LogError($"Failed to save HTML for '{filePath}': {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                LogError($"Error processing file '{filePath}': {ex.Message}\n{ex.StackTrace}");
            }
        }

        private bool WaitForFileReady(string filePath, TimeSpan timeout)
        {
            DateTime start = DateTime.Now;
            while (DateTime.Now - start < timeout)
            {
                try
                {
                    using (FileStream stream = File.Open(filePath, FileMode.Open, FileAccess.Read, FileShare.None))
                    {
                        if (stream.Length > 0)
                        {
                            return true;
                        }
                    }
                }
                catch (IOException)
                {
                    // File is still locked; wait a bit and retry
                }
                Thread.Sleep(500);
            }
            return false;
        }

        private string GetUniqueFilePath(string basePath)
        {
            string directory = Path.GetDirectoryName(basePath) ?? string.Empty;
            string fileName = Path.GetFileNameWithoutExtension(basePath);
            string extension = Path.GetExtension(basePath);
            int counter = 1;
            string candidate = basePath;

            while (File.Exists(candidate))
            {
                candidate = Path.Combine(directory, $"{fileName}_{counter}{extension}");
                counter++;
            }

            return candidate;
        }

        private void EnsureDirectoriesExist()
        {
            try
            {
                if (!Directory.Exists(_inputFolder))
                    Directory.CreateDirectory(_inputFolder);

                if (!Directory.Exists(_outputFolder))
                    Directory.CreateDirectory(_outputFolder);
            }
            catch (Exception ex)
            {
                LogError("Failed to ensure directories exist: " + ex.Message);
            }
        }

        private void LogInfo(string message)
        {
            // Simple console logging; replace with proper logging if needed.
            Console.WriteLine("INFO: " + message);
        }

        private void LogError(string message)
        {
            // Simple console logging; replace with proper logging if needed.
            Console.WriteLine("ERROR: " + message);
        }

        // Entry point
        public static void Main(string[] args)
        {
            // When running as a console app for debugging, allow manual start/stop.
            if (Environment.UserInteractive)
            {
                ExcelToHtmlService service = new ExcelToHtmlService();
                Console.WriteLine("Starting service in console mode. Press Enter to stop...");
                service.OnStart(args);
                Console.ReadLine();
                service.OnStop();
            }
            else
            {
                Console.WriteLine("Non‑interactive mode is not supported in this simplified implementation.");
            }
        }
    }
}
