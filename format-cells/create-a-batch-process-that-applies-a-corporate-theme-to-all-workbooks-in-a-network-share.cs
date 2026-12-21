// Title: Batch apply a corporate theme to all Excel workbooks on a network share using Aspose.Cells for .NET
// Common Searches: C# script to set corporate theme colors for every .xlsx file on a shared drive with Aspose.Cells | How to recursively update Excel workbook themes in a network folder using Aspose.Cells .NET | Automate applying a custom theme to multiple Excel files in a UNC path with Aspose.Cells | Aspose.Cells batch processing to change theme colors across all workbooks in a directory | Apply corporate branding theme to Excel files programmatically in C#
// Tags: batch apply theme colors Aspose.Cells | set corporate theme Aspose.Cells C# | recursive Excel workbook processing network share | update default style theme color Aspose.Cells | enumerate Excel files in UNC path C#

using System;
using System.Collections.Generic;
using System.Drawing;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace BatchThemeApplier
{
    // A C# console utility that receives a network‑share path, recursively enumerates all Excel files (.xls, .xlsx, .xlsm, .xlsb), loads each workbook with Aspose.Cells, applies a predefined corporate ThemeColor mapping via SetThemeColor, optionally adjusts the default style to use the new Accent1 color, saves the workbook in place, and logs progress and errors to the console or an optional log file.
    class Program
    {
        // Define the corporate theme colors.
        // Adjust the mapping as needed for your corporate branding.
        private static readonly Dictionary<ThemeColorType, Color> CorporateTheme = new Dictionary<ThemeColorType, Color>
        {
            { ThemeColorType.Accent1, Color.FromArgb(0, 112, 192) },      // Corporate Blue
            { ThemeColorType.Accent2, Color.FromArgb(255, 192, 0) },      // Corporate Gold
            { ThemeColorType.Accent3, Color.FromArgb(0, 176, 80) },       // Corporate Green
            { ThemeColorType.Accent4, Color.FromArgb(192, 0, 0) },        // Corporate Red
            { ThemeColorType.Accent5, Color.FromArgb(112, 48, 160) },     // Corporate Purple
            { ThemeColorType.Accent6, Color.FromArgb(255, 0, 0) },        // Corporate Bright Red
            { ThemeColorType.Hyperlink, Color.FromArgb(0, 0, 255) },      // Standard hyperlink blue
            { ThemeColorType.FollowedHyperlink, Color.FromArgb(128, 0, 128) } // Standard followed hyperlink purple
        };

        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: BatchThemeApplier <NetworkSharePath> [<LogFilePath>]");
                return;
            }

            string rootPath = args[0];
            string? logFilePath = args.Length > 1 ? args[1] : null;

            if (!Directory.Exists(rootPath))
            {
                Console.WriteLine($"Error: The directory \"{rootPath}\" does not exist.");
                return;
            }

            // Prepare a simple logger.
            Action<string> logger = message =>
            {
                Console.WriteLine(message);
                if (!string.IsNullOrEmpty(logFilePath))
                {
                    try
                    {
                        File.AppendAllText(logFilePath, $"{DateTime.Now:u} {message}{Environment.NewLine}");
                    }
                    catch
                    {
                        // Swallow logging errors to avoid breaking the batch.
                    }
                }
            };

            logger($"Starting corporate theme application on \"{rootPath}\".");

            // Supported Excel file extensions.
            string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };

            // Enumerate all files recursively.
            IEnumerable<string> workbookFiles;
            try
            {
                workbookFiles = Directory.EnumerateFiles(rootPath, "*.*", SearchOption.AllDirectories);
            }
            catch (Exception ex)
            {
                logger($"Failed to enumerate files: {ex.Message}");
                return;
            }

            int processedCount = 0;
            int errorCount = 0;

            foreach (string filePath in workbookFiles)
            {
                // Skip non‑Excel files.
                if (!extensions.Contains(Path.GetExtension(filePath), StringComparer.OrdinalIgnoreCase))
                    continue;

                // Ensure the file still exists before attempting to open it.
                if (!File.Exists(filePath))
                {
                    logger($"File not found (skipped): {filePath}");
                    continue;
                }

                logger($"Processing file: {filePath}");

                try
                {
                    // Load the workbook.
                    using (Workbook workbook = new Workbook(filePath))
                    {
                        // Apply each corporate theme color.
                        foreach (var kvp in CorporateTheme)
                        {
                            workbook.SetThemeColor(kvp.Key, kvp.Value);
                        }

                        // OPTIONAL: Update the default style to use the new theme colors.
                        // Example: set default font to use Accent1 as its theme color.
                        Style defaultStyle = workbook.DefaultStyle;
                        defaultStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
                        workbook.DefaultStyle = defaultStyle;

                        // Save back to the original location (overwrites the file).
                        workbook.Save(filePath);
                    }

                    logger($"Successfully updated: {filePath}");
                    processedCount++;
                }
                catch (Exception ex)
                {
                    logger($"Error processing \"{filePath}\": {ex.Message}");
                    errorCount++;
                }
            }

            logger($"Batch processing completed. Files updated: {processedCount}, Errors: {errorCount}");
        }
    }
}
