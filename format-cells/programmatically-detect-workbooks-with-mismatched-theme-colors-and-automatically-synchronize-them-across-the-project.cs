// Title: C# utility to detect and synchronize Excel workbook theme colors across a folder using Aspose.Cells
// Common Searches: how to programmatically compare Excel workbook theme colors with Aspose.Cells in C# | C# script to apply a reference theme to multiple .xlsx files using Aspose.Cells | detect mismatched theme colors in Excel files and synchronize them automatically | Aspose.Cells GetThemeColor SetThemeColor example for batch processing workbooks | batch update Excel theme colors across project folder C# Aspose.Cells
// Tags: batch compare workbook theme colors Aspose.Cells | apply reference theme to .xlsx files C# | synchronize Excel theme colors programmatically | capture theme colors dictionary Aspose.Cells | set theme colors across multiple workbooks C#

using System;
using System.IO;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;

namespace ThemeSyncTool
{
    // The tool scans a folder for .xlsx files, uses the first workbook as a reference, captures its theme colors via GetThemeColor, compares each subsequent workbook's theme dictionary, and when differences are found, updates the workbook's theme colors with SetThemeColor and overwrites the file.
    class Program
    {
        /// <param name="args">
        /// Optional: first argument is the folder path to scan.
        /// If omitted, the current directory is used.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the folder to process
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: Folder \"{folderPath}\" does not exist.");
                return;
            }

            // Gather all .xlsx files (you can extend to other formats if needed)
            string[] workbookFiles = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (workbookFiles.Length == 0)
            {
                Console.WriteLine("No Excel workbooks (*.xlsx) found in the specified folder.");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Length} workbook(s) in \"{folderPath}\".");

            // Load the first workbook to serve as the reference theme
            Workbook referenceWorkbook = null;
            try
            {
                referenceWorkbook = new Workbook(workbookFiles[0]);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load reference workbook \"{workbookFiles[0]}\": {ex.Message}");
                return;
            }

            // Capture the reference theme colors
            var referenceTheme = CaptureThemeColors(referenceWorkbook);
            Console.WriteLine($"Using \"{Path.GetFileName(workbookFiles[0])}\" as the reference theme.");

            // Process remaining workbooks
            int synchronizedCount = 0;
            for (int i = 0; i < workbookFiles.Length; i++)
            {
                string filePath = workbookFiles[i];

                // Skip the reference workbook itself
                if (i == 0) continue;

                Workbook wb = null;
                try
                {
                    wb = new Workbook(filePath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{Path.GetFileName(filePath)}\": {ex.Message}");
                    continue;
                }

                var currentTheme = CaptureThemeColors(wb);
                if (!ThemesAreEqual(referenceTheme, currentTheme))
                {
                    Console.WriteLine($"Theme mismatch detected in \"{Path.GetFileName(filePath)}\". Synchronizing...");

                    // Apply reference theme to the workbook
                    ApplyThemeColors(wb, referenceTheme);

                    // Save the synchronized workbook (overwrite original)
                    try
                    {
                        wb.Save(filePath);
                        Console.WriteLine($"Successfully synchronized \"{Path.GetFileName(filePath)}\".");
                        synchronizedCount++;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save synchronized workbook \"{Path.GetFileName(filePath)}\": {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine($"\"{Path.GetFileName(filePath)}\" already matches the reference theme.");
                }
            }

            Console.WriteLine();
            Console.WriteLine($"Processing complete. {synchronizedCount} workbook(s) were synchronized.");
        }

        /// <summary>
        /// Captures all theme colors of a workbook into a dictionary.
        /// </summary>
        /// <param name="workbook">The workbook to inspect.</param>
        /// <returns>Dictionary mapping ThemeColorType to its Color.</returns>
        private static Dictionary<ThemeColorType, Color> CaptureThemeColors(Workbook workbook)
        {
            var themeColors = new Dictionary<ThemeColorType, Color>();
            foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
            {
                try
                {
                    Color color = workbook.GetThemeColor(type);
                    themeColors[type] = color;
                }
                catch
                {
                    // If a particular type is not supported, skip it.
                }
            }
            return themeColors;
        }

        /// <summary>
        /// Determines whether two theme dictionaries are identical.
        /// </summary>
        private static bool ThemesAreEqual(Dictionary<ThemeColorType, Color> a, Dictionary<ThemeColorType, Color> b)
        {
            if (a.Count != b.Count) return false;

            foreach (var kvp in a)
            {
                if (!b.TryGetValue(kvp.Key, out Color otherColor))
                    return false;

                if (!kvp.Value.Equals(otherColor))
                    return false;
            }
            return true;
        }

        /// <summary>
        /// Applies a set of theme colors to a workbook.
        /// </summary>
        /// <param name="workbook">Workbook to modify.</param>
        /// <param name="themeColors">Theme colors to apply.</param>
        private static void ApplyThemeColors(Workbook workbook, Dictionary<ThemeColorType, Color> themeColors)
        {
            foreach (var kvp in themeColors)
            {
                try
                {
                    workbook.SetThemeColor(kvp.Key, kvp.Value);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Unable to set theme color {kvp.Key} - {ex.Message}");
                }
            }
        }
    }
}
