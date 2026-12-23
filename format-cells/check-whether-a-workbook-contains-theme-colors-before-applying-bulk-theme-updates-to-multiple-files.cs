using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

class Program
{
    /// <summary>
    /// Entry point. Expects one argument – the folder that contains the Excel files to process.
    /// The program checks each workbook for an existing theme before applying a bulk theme update.
    /// </summary>
    static void Main(string[] args)
    {
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <folderPath>");
            return;
        }

        string folderPath = args[0];

        if (!Directory.Exists(folderPath))
        {
            Console.WriteLine($"Error: Folder \"{folderPath}\" does not exist.");
            return;
        }

        // Define the theme change we want to apply to every workbook that has a theme.
        // In this example we change the Accent1 color to Orange.
        ThemeColorType targetThemeColor = ThemeColorType.Accent1;
        Color newColor = Color.Orange;

        string[] files = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);
        if (files.Length == 0)
        {
            Console.WriteLine($"No .xlsx files found in \"{folderPath}\".");
            return;
        }

        foreach (string filePath in files)
        {
            try
            {
                Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                // Load the workbook
                Workbook wb = new Workbook(filePath);

                // Check whether the workbook contains a theme.
                // The Theme property returns the theme name; it is null or empty when no theme is present.
                bool hasTheme = !string.IsNullOrEmpty(wb.Theme);

                if (!hasTheme)
                {
                    Console.WriteLine("  No theme detected – skipping bulk update.");
                    continue;
                }

                Console.WriteLine($"  Theme detected: \"{wb.Theme}\". Applying bulk update...");

                // Apply the bulk theme change.
                wb.SetThemeColor(targetThemeColor, newColor);

                // OPTIONAL: Demonstrate that the theme change is reflected in a cell style.
                // Create a style that uses the updated theme color.
                Style demoStyle = wb.CreateStyle();
                demoStyle.Font.ThemeColor = new ThemeColor(targetThemeColor, 0.0);
                demoStyle.Font.Size = 12;
                demoStyle.Font.IsBold = true;

                // Apply the style to cell A1 of the first worksheet.
                Worksheet ws = wb.Worksheets[0];
                Cell demoCell = ws.Cells["A1"];
                demoCell.PutValue($"Accent1 set to {newColor.Name}");
                demoCell.SetStyle(demoStyle);

                // Save the workbook back (overwrite original file).
                wb.Save(filePath);
                Console.WriteLine("  Bulk theme update applied and file saved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"  Error processing \"{Path.GetFileName(filePath)}\": {ex.Message}");
            }
        }

        Console.WriteLine("Processing completed.");
    }
}