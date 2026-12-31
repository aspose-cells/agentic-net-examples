using System;
using System.IO;
using Aspose.Cells;

namespace BatchXlsxToHtml
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Usage:
        ///   BatchXlsxToHtml.exe [sourceDirectory]
        /// If no directory is provided, the current working directory is used.
        /// </summary>
        static void Main(string[] args)
        {
            // Determine the source directory
            string sourceDirectory;
            if (args.Length > 0)
            {
                sourceDirectory = args[0];
                if (!Directory.Exists(sourceDirectory))
                {
                    Console.Error.WriteLine($"Error: The specified directory does not exist: {sourceDirectory}");
                    Environment.Exit(1);
                }
            }
            else
            {
                sourceDirectory = Directory.GetCurrentDirectory();
            }

            Console.WriteLine($"Scanning directory: {sourceDirectory}");

            // Get all .xlsx files (case‑insensitive)
            string[] xlsxFiles;
            try
            {
                xlsxFiles = Directory.GetFiles(sourceDirectory, "*.xlsx", SearchOption.TopDirectoryOnly);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to enumerate files in directory '{sourceDirectory}': {ex.Message}");
                Environment.Exit(1);
                return; // unreachable, but required for compiler
            }

            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine("No XLSX files found. Exiting.");
                return;
            }

            foreach (string xlsxPath in xlsxFiles)
            {
                string fileName = Path.GetFileNameWithoutExtension(xlsxPath);
                string htmlPath = Path.Combine(sourceDirectory, fileName + ".html");

                try
                {
                    // Load the workbook from the XLSX file
                    Workbook workbook = new Workbook(xlsxPath);

                    // Save as HTML using default conversion settings
                    workbook.Save(htmlPath, SaveFormat.Html);

                    Console.WriteLine($"Converted: '{xlsxPath}' → '{htmlPath}'");
                }
                catch (Exception ex)
                {
                    Console.Error.WriteLine($"Failed to convert '{xlsxPath}': {ex.Message}");
                    // Continue with next file instead of aborting the whole batch
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }
    }
}