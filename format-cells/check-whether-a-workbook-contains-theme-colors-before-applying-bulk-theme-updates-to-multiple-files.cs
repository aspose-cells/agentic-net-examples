// Title: Detect workbook theme and apply bulk theme color changes to multiple Excel files using Aspose.Cells for .NET
// Common Searches: how to check if an Excel workbook has a theme with Aspose.Cells in C# | bulk change Excel theme accent colors across many .xlsx files using Aspose.Cells | apply SetThemeColor only when workbook.Theme is not empty in C# | C# program to update Excel theme colors conditionally for files in a folder | Aspose.Cells detect theme before modifying theme colors
// Tags: detect workbook theme Aspose.Cells C# | bulk update Excel theme colors Aspose.Cells | conditional SetThemeColor operation | process multiple .xlsx files Aspose.Cells | theme presence check before modification | set accent1 color Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace BulkThemeUpdater
{
    // The example loads each .xlsx file from a source folder, checks the Workbook.Theme property to see if a theme exists, and when a theme is present it updates theme colors (e.g., Accent1 and Text1) using SetThemeColor before saving the workbook to an output folder.
    class Program
    {
        /// <param name="workbook">The workbook to inspect.</param>
        /// <returns>True if a theme is present; otherwise false.</returns>
        private static bool HasTheme(Workbook workbook)
        {
            // The Theme property returns a string with the theme name.
            // For workbooks created from scratch the default theme name is usually "Office".
            // If the workbook was created without any theme (unlikely) the property may be null or empty.
            return !string.IsNullOrEmpty(workbook.Theme);
        }

        /// <summary>
        /// Applies a bulk theme update to the given workbook.
        /// In this example we change the Accent1 theme color to a custom color.
        /// </summary>
        /// <param name="workbook">The workbook to modify.</param>
        private static void ApplyBulkThemeUpdate(Workbook workbook)
        {
            // Example: change Accent1 to a bright orange.
            Color newAccent1 = Color.FromArgb(255, 165, 0); // Orange
            workbook.SetThemeColor(ThemeColorType.Accent1, newAccent1);

            // You can add more theme color changes here if needed.
            // For demonstration we also change Text1 to a dark gray.
            workbook.SetThemeColor(ThemeColorType.Text1, Color.FromArgb(64, 64, 64));
        }

        static void Main(string[] args)
        {
            // Validate input arguments.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BulkThemeUpdater <sourceFolder> <outputFolder>");
                return;
            }

            string sourceFolder = args[0];
            string outputFolder = args[1];

            if (!Directory.Exists(sourceFolder))
            {
                Console.WriteLine($"Source folder does not exist: {sourceFolder}");
                return;
            }

            // Ensure the output folder exists.
            Directory.CreateDirectory(outputFolder);

            // Process each .xlsx file in the source folder (non‑recursive for simplicity).
            string[] files = Directory.GetFiles(sourceFolder, "*.xlsx", SearchOption.TopDirectoryOnly);
            if (files.Length == 0)
            {
                Console.WriteLine("No .xlsx files found in the source folder.");
                return;
            }

            foreach (string filePath in files)
            {
                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // Check if the workbook contains a theme.
                    if (HasTheme(workbook))
                    {
                        Console.WriteLine("  Theme detected. Applying bulk theme updates...");

                        // Apply the bulk theme changes.
                        ApplyBulkThemeUpdate(workbook);

                        // Build the output file path.
                        string outputFilePath = Path.Combine(outputFolder, Path.GetFileName(filePath));

                        // Save the modified workbook.
                        workbook.Save(outputFilePath, SaveFormat.Xlsx);
                        Console.WriteLine($"  Saved updated workbook to: {outputFilePath}");
                    }
                    else
                    {
                        Console.WriteLine("  No theme found. Skipping bulk update.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Error processing file '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }

            Console.WriteLine("Bulk theme update operation completed.");
        }
    }
}
