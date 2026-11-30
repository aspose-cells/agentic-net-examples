// Title: Batch replace the Accent3 theme color with a custom green shade in multiple XLSX workbooks using Aspose.Cells for .NET
// Common Searches: C# program to change Excel Accent3 theme color to a specific RGB value in all files of a folder | How to update the palette index for Accent3 across many .xlsx files with Aspose.Cells | Automate bulk Excel theme color replacement using Aspose.Cells ChangePalette method | Process a directory of workbooks and set Accent3 to custom green using Aspose.Cells .NET API
// Tags: Aspose.Cells ChangePalette batch update XLSX | replace Accent3 theme color C# | custom green palette index 9 Aspose.Cells | bulk Excel theme color modification .NET | iterate folder XLSX files Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace Accent3Replacer
{
    // The utility accepts a folder path, enumerates all .xlsx files, loads each workbook with Aspose.Cells, replaces the Accent3 palette entry (index 9) with a custom green RGB color via ChangePalette, and saves the workbooks back, enabling bulk theme‑color updates.
    class Program
    {
        // Index of the Accent3 color in the standard 56‑color palette.
        // In the default Excel palette Accent3 corresponds to index 9.
        // If you observe a different index in your files, adjust this constant.
        private const int Accent3PaletteIndex = 9;

        // Define the custom green shade you want to use.
        // Example: a medium green (RGB 0, 176, 80).
        private static readonly Color CustomGreen = Color.FromArgb(0, 176, 80);

        static void Main(string[] args)
        {
            // Validate arguments.
            if (args.Length < 1)
            {
                Console.WriteLine("Usage: Accent3Replacer <folderPath>");
                return;
            }

            string folderPath = args[0];

            if (!Directory.Exists(folderPath))
            {
                Console.WriteLine($"Error: The folder \"{folderPath}\" does not exist.");
                return;
            }

            // Get all .xlsx files in the folder (non‑recursive).
            string[] files = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (files.Length == 0)
            {
                Console.WriteLine($"No .xlsx files found in \"{folderPath}\".");
                return;
            }

            Console.WriteLine($"Processing {files.Length} file(s) in \"{folderPath}\"...");

            foreach (string filePath in files)
            {
                try
                {
                    Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                    // Load the workbook.
                    Workbook workbook = new Workbook(filePath);

                    // Replace the Accent3 palette entry with the custom green.
                    // This will affect all cells/styles that use the Accent3 theme color.
                    workbook.ChangePalette(CustomGreen, Accent3PaletteIndex);

                    // Save the workbook back to the same file (overwrites original).
                    workbook.Save(filePath, SaveFormat.Xlsx);

                    Console.WriteLine("  Success.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"  Failed: {ex.Message}");
                }
            }

            Console.WriteLine("Processing completed.");
        }
    }
}
