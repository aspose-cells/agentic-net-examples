// Title: Change the Dark1 (Text1) theme color to a custom hexadecimal value and save the workbook with Aspose.Cells for .NET
// Common Searches: how to set a custom hex color for the Dark1 theme in an Excel workbook using Aspose.Cells C# | Aspose.Cells C# change Text1 theme color from a command‑line argument | replace Excel theme Dark1 color programmatically and save as XLSX with Aspose.Cells | C# console app to modify Excel theme colors using Workbook.SetThemeColor | load existing workbook or create a new one then update its theme color in Aspose.Cells
// Tags: set theme color using SetThemeColor ThemeColorType.Text1 | update Dark1 theme color in Excel with Aspose.Cells | apply custom hexadecimal color to Excel theme via C# | save modified workbook as XLSX using Aspose.Cells | load or create workbook before theme modification | parse hex color argument for Aspose.Cells example

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ThemeColorUpdater
{
    // This C# console example reads a hexadecimal color from the command line, optionally loads an existing workbook or creates a new one, changes the Dark1 (Text1) theme color using Workbook.SetThemeColor, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ---------- Validate and parse arguments ----------
                if (args.Length < 1)
                {
                    Console.WriteLine("Usage: ThemeColorUpdater <HexColor> [SourceWorkbook] [DestinationWorkbook]");
                    return;
                }

                string hexColor = args[0].Trim();

                // Ensure the string starts with '#'
                if (!hexColor.StartsWith("#"))
                    hexColor = "#" + hexColor;

                // Convert hex string to System.Drawing.Color
                Color newDark1Color;
                try
                {
                    newDark1Color = ColorTranslator.FromHtml(hexColor);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error parsing color '{hexColor}': {ex.Message}");
                    return;
                }

                // Determine source workbook path (if any)
                string sourcePath = args.Length >= 2 ? args[1] : null;
                // Determine destination path
                string destPath = args.Length >= 3 ? args[2] : "ModifiedWorkbook.xlsx";

                // ---------- Load or create workbook ----------
                Workbook workbook;
                if (!string.IsNullOrEmpty(sourcePath))
                {
                    if (!File.Exists(sourcePath))
                    {
                        Console.WriteLine($"Source file not found: {sourcePath}");
                        return;
                    }

                    workbook = new Workbook(sourcePath);
                }
                else
                {
                    // Create a new empty workbook
                    workbook = new Workbook();
                }

                // ---------- Change the Dark1 theme color ----------
                // In Aspose.Cells, Dark1 corresponds to ThemeColorType.Text1.
                try
                {
                    workbook.SetThemeColor(ThemeColorType.Text1, newDark1Color);
                    Console.WriteLine($"Dark1 (Text1) theme color changed to {hexColor}.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error setting theme color: {ex.Message}");
                    return;
                }

                // ---------- Save the modified workbook ----------
                try
                {
                    workbook.Save(destPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved to '{destPath}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error saving workbook: {ex.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
