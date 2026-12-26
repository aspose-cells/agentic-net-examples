using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookTabIdBackupDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage:
        ///   WorkbookTabIdBackupDemo.exe <inputWorkbookPath> [outputWorkbookPath] [backupDirectory]
        /// If outputWorkbookPath is omitted, the original file will be overwritten after backup.
        /// If backupDirectory is omitted, a backup file will be created in the same folder as the input file.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Error: No input workbook path provided.");
                    Console.WriteLine("Usage: WorkbookTabIdBackupDemo.exe <inputWorkbookPath> [outputWorkbookPath] [backupDirectory]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: Input file '{inputPath}' does not exist.");
                    return;
                }

                // Determine output path
                string outputPath;
                if (args.Length >= 2 && !string.IsNullOrWhiteSpace(args[1]))
                {
                    outputPath = args[1];
                }
                else
                {
                    // Overwrite original after backup
                    outputPath = inputPath;
                }

                // Determine backup directory
                string backupDir;
                if (args.Length >= 3 && !string.IsNullOrWhiteSpace(args[2]))
                {
                    backupDir = args[2];
                }
                else
                {
                    backupDir = Path.GetDirectoryName(Path.GetFullPath(inputPath));
                }

                // Ensure backup directory exists
                if (!Directory.Exists(backupDir))
                {
                    Directory.CreateDirectory(backupDir);
                }

                // Create backup file name with timestamp
                string timestamp = DateTime.Now.ToString("yyyyMMdd_HHmmss");
                string backupFileName = $"{Path.GetFileNameWithoutExtension(inputPath)}_backup_{timestamp}{Path.GetExtension(inputPath)}";
                string backupPath = Path.Combine(backupDir, backupFileName);

                // Perform the backup (copy original file)
                File.Copy(inputPath, backupPath, overwrite: true);
                Console.WriteLine($"Backup created at: {backupPath}");

                // Load the workbook (from original location)
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded. Worksheet count: {workbook.Worksheets.Count}");

                // Modify TabId for each worksheet
                // For demonstration, set TabId to (index + 100)
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet ws = workbook.Worksheets[i];
                    int originalTabId = ws.TabId;
                    int newTabId = i + 100;
                    ws.TabId = newTabId;
                    Console.WriteLine($"Worksheet '{ws.Name}': TabId changed from {originalTabId} to {newTabId}");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Modified workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}