using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace Accent3Replacer
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// </summary>
        /// <param name="args">
        /// Optional command‑line arguments.
        /// args[0] – path to the folder containing the XLSX files.
        /// If not supplied, the current directory is used.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the folder to process
            string sourceFolder = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Error: Folder \"{sourceFolder}\" does not exist.");
                return;
            }

            // Define the custom green shade (you can change the RGB values as needed)
            Color customGreen = Color.FromArgb(0, 176, 80); // a medium‑green

            // Get all .xlsx files in the folder (non‑recursive)
            string[] xlsxFiles = Directory.GetFiles(sourceFolder, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine($"No XLSX files found in \"{sourceFolder}\".");
                return;
            }

            Console.WriteLine($"Processing {xlsxFiles.Length} file(s) in \"{sourceFolder}\"...");

            foreach (string filePath in xlsxFiles)
            {
                // Ensure the file actually exists before attempting to load it
                if (!File.Exists(filePath))
                {
                    Console.WriteLine($"Skipped missing file: {Path.GetFileName(filePath)}");
                    continue;
                }

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Replace the Accent3 theme color with the custom green
                    // Workbook.SetThemeColor is the correct API (not Theme.SetThemeColor)
                    workbook.SetThemeColor(ThemeColorType.Accent3, customGreen);

                    // Save the workbook back to the same file (overwrites the original)
                    workbook.Save(filePath, SaveFormat.Xlsx);

                    Console.WriteLine($"Successfully updated: {Path.GetFileName(filePath)}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}