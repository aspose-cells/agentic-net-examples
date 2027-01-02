using System;
using System.IO;
using Aspose.Cells;

namespace WatchWindowLoader
{
    class Program
    {
        /// <summary>
        /// Loads a previously saved Watch Window configuration file and applies it to the active workbook.
        /// Usage:
        ///   WatchWindowLoader.exe <workbookPath> <watchConfigPath> [outputPath]
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: WatchWindowLoader.exe <workbookPath> <watchConfigPath> [outputPath]");
                return;
            }

            string workbookPath = args[0];
            string watchConfigPath = args[1];
            string outputPath = args.Length >= 3
                ? args[2]
                : Path.Combine(
                    Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory,
                    Path.GetFileNameWithoutExtension(workbookPath) + "_WithWatches" + Path.GetExtension(workbookPath));

            // Verify input files exist
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                return;
            }

            if (!File.Exists(watchConfigPath))
            {
                Console.WriteLine($"Error: Watch configuration file not found at '{watchConfigPath}'.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded: '{workbookPath}'");

                bool anyWatchLoaded = false;

                // Read watch configuration (expected to be a list of cell addresses, one per line)
                string[] watchLines = File.ReadAllLines(watchConfigPath);

                // Attempt to apply the watch configuration to each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    try
                    {
                        foreach (string line in watchLines)
                        {
                            string cellName = line.Trim();
                            if (string.IsNullOrEmpty(cellName))
                                continue;

                            // Add the cell to the watch collection; duplicate entries will be ignored by the API
                            sheet.CellWatches.Add(cellName);
                        }

                        Console.WriteLine($"Watch configuration applied to worksheet '{sheet.Name}'.");
                        anyWatchLoaded = true;
                    }
                    catch (Exception ex)
                    {
                        // If adding watches fails for this worksheet, log and continue.
                        Console.WriteLine($"Info: Could not apply watches to worksheet '{sheet.Name}'. Reason: {ex.Message}");
                    }
                }

                if (!anyWatchLoaded)
                {
                    Console.WriteLine("Warning: No watch configuration was applied to any worksheet.");
                }
                else
                {
                    // Set the first worksheet as the active sheet
                    workbook.Worksheets.ActiveSheetIndex = 0;
                    workbook.Worksheets[0].IsSelected = true;
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook with the applied watches
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved with watch window applied: '{outputPath}'");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}