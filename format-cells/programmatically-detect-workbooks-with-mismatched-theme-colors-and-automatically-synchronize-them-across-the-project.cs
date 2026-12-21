// Title: Synchronize mismatched Excel workbook theme colors across a folder using Aspose.Cells in C#
// Common Searches: c# code to copy theme colors from a reference Excel file to other workbooks with Aspose.Cells | detect workbooks with different theme colors and update them in bulk using Aspose.Cells .NET | batch process .xlsx files to ensure consistent theme colors via Aspose.Cells GetThemeColor SetThemeColor | how to compare Excel workbook theme palettes and apply a common theme in C# | automate Excel theme synchronization across multiple files with Aspose.Cells library
// Tags: Aspose.Cells batch theme color synchronization | compare Excel workbook theme palettes .NET | set Excel theme colors programmatically C# | detect mismatched workbook themes Aspose | apply reference theme to multiple .xlsx files

using System;
using System.IO;
using System.Drawing;
using System.Collections.Generic;
using Aspose.Cells;

namespace ThemeSyncTool
{
    // The utility scans a specified folder for .xlsx workbooks, uses the first file as a reference theme, extracts its ThemeColorType values with GetThemeColor, compares each subsequent workbook's theme colors, and when differences are found applies the reference colors via SetThemeColor before saving, ensuring consistent Excel themes across the project.
    class Program
    {
        // List of all theme color types that Aspose.Cells supports.
        private static readonly ThemeColorType[] ThemeTypes = new ThemeColorType[]
        {
            ThemeColorType.Background1,
            ThemeColorType.Text1,
            ThemeColorType.Background2,
            ThemeColorType.Text2,
            ThemeColorType.Accent1,
            ThemeColorType.Accent2,
            ThemeColorType.Accent3,
            ThemeColorType.Accent4,
            ThemeColorType.Accent5,
            ThemeColorType.Accent6,
            ThemeColorType.Hyperlink,
            ThemeColorType.FollowedHyperlink
        };

        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Determine the folder that contains the workbooks.
            //    If a folder path is supplied as a command‑line argument,
            //    use it; otherwise use the current directory.
            // ------------------------------------------------------------
            string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: Folder \"{folderPath}\" does not exist.");
                return;
            }

            // ------------------------------------------------------------
            // 2. Gather all .xlsx files in the folder (non‑recursive).
            // ------------------------------------------------------------
            string[] workbookFiles = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (workbookFiles.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in \"{folderPath}\".");
                return;
            }

            Console.WriteLine($"Found {workbookFiles.Length} workbook(s) in \"{folderPath}\".");

            // ------------------------------------------------------------
            // 3. Load the first workbook and treat its theme as the
            //    reference theme for the whole project.
            // ------------------------------------------------------------
            Workbook referenceWorkbook = null;
            Dictionary<ThemeColorType, Color> referenceTheme = null;

            try
            {
                referenceWorkbook = new Workbook(workbookFiles[0]);
                referenceTheme = ExtractThemeColors(referenceWorkbook);
                Console.WriteLine($"Using \"{Path.GetFileName(workbookFiles[0])}\" as the reference theme.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load reference workbook \"{workbookFiles[0]}\": {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 4. Iterate over all workbooks, compare their themes with the
            //    reference, and synchronize if needed.
            // ------------------------------------------------------------
            foreach (string filePath in workbookFiles)
            {
                // Skip the reference workbook – it already has the correct theme.
                if (string.Equals(filePath, workbookFiles[0], StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                try
                {
                    Workbook wb = new Workbook(filePath);
                    var currentTheme = ExtractThemeColors(wb);

                    if (ThemesAreEqual(referenceTheme, currentTheme))
                    {
                        Console.WriteLine($"[OK] \"{Path.GetFileName(filePath)}\" already matches the reference theme.");
                    }
                    else
                    {
                        Console.WriteLine($"[SYNC] \"{Path.GetFileName(filePath)}\" theme differs – synchronizing...");

                        // Apply each theme color from the reference theme.
                        foreach (var kvp in referenceTheme)
                        {
                            wb.SetThemeColor(kvp.Key, kvp.Value);
                        }

                        // Save the workbook back to the same file (overwrites).
                        wb.Save(filePath);
                        Console.WriteLine($"[DONE] \"{Path.GetFileName(filePath)}\" synchronized.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"[ERROR] Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
                }
            }

            Console.WriteLine("Theme synchronization completed.");
        }

        /// <param name="wb">The workbook to inspect.</param>
        /// <returns>Dictionary mapping ThemeColorType to its Color.</returns>
        private static Dictionary<ThemeColorType, Color> ExtractThemeColors(Workbook wb)
        {
            var dict = new Dictionary<ThemeColorType, Color>();
            foreach (ThemeColorType type in ThemeTypes)
            {
                // GetThemeColor returns a System.Drawing.Color.
                Color color = wb.GetThemeColor(type);
                dict[type] = color;
            }
            return dict;
        }

        /// <summary>
        /// Compares two theme dictionaries for equality.
        /// </summary>
        /// <param name="a">First theme dictionary.</param>
        /// <param name="b">Second theme dictionary.</param>
        /// <returns>True if all colors match; otherwise false.</returns>
        private static bool ThemesAreEqual(Dictionary<ThemeColorType, Color> a, Dictionary<ThemeColorType, Color> b)
        {
            foreach (ThemeColorType type in ThemeTypes)
            {
                if (!a.ContainsKey(type) || !b.ContainsKey(type))
                    return false; // Should never happen, but guard against it.

                if (!a[type].Equals(b[type]))
                    return false;
            }
            return true;
        }
    }
}
