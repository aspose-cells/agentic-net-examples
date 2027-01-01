// Title: Update the Light2 theme color to a lighter shade and apply a dark font style to a range in an Excel workbook using Aspose.Cells for .NET
// Common Searches: how to change the Light2 theme color to a lighter shade with Aspose.Cells C# | apply black font on a light theme background for a cell range using Aspose.Cells | set workbook theme background color programmatically in Aspose.Cells .NET | use SetThemeColor to modify Background2 when Light2 is unavailable in Aspose.Cells | create a style with ThemeColor background and dark text in Aspose.Cells
// Tags: Aspose.Cells SetThemeColor Light2 background | Aspose.Cells theme color customization .NET | Aspose.Cells style with ThemeColor background | Aspose.Cells dark font on light theme | Aspose.Cells apply style to range

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ThemeUpdateExample
{
    // The example loads or creates a workbook, updates the Light2 (or fallback Background2) theme color to a lighter pastel yellow, defines a style that uses this theme background with black font, applies the style to cells A1:E10, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputPath = "input.xlsx";
            const string outputPath = "output.xlsx";

            Workbook workbook = null;

            try
            {
                // Load existing workbook if present; otherwise create a new one.
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook because the input file was not found.");
                }

                // -----------------------------------------------------------------
                // 1. Update the theme's Light2 (or Background2 if Light2 unavailable) color to a lighter shade.
                // -----------------------------------------------------------------
                Color lighterLight2 = Color.FromArgb(255, 255, 200); // Light pastel yellow
                // Use ThemeColorType.Background2 as a fallback for Light2 in older Aspose.Cells versions.
                workbook.SetThemeColor(ThemeColorType.Background2, lighterLight2);
                Console.WriteLine($"Theme Background2 color updated to {lighterLight2}.");

                // -----------------------------------------------------------------
                // 2. Create a style that uses the updated Background2 as background
                //    and ensures dark (readable) text.
                // -----------------------------------------------------------------
                Style style = workbook.CreateStyle();
                // Reference the theme color (tint 0 means no additional tint)
                style.BackgroundThemeColor = new ThemeColor(ThemeColorType.Background2, 0);
                style.Pattern = BackgroundType.Solid; // Ensure background is visible
                style.Font.Color = Color.Black;       // Dark text for readability
                style.IsFontApplied = true;
                style.IsFillApplied = true;

                // -----------------------------------------------------------------
                // 3. Apply the style to a range of cells.
                // -----------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data.
                for (int row = 0; row < 10; row++)
                {
                    for (int col = 0; col < 5; col++)
                    {
                        sheet.Cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                    }
                }

                // Apply the style to the range A1:E10.
                Aspose.Cells.Range range = sheet.Cells.CreateRange("A1", "E10");
                range.ApplyStyle(style, new StyleFlag { All = true });

                // -----------------------------------------------------------------
                // 4. Save the workbook.
                // -----------------------------------------------------------------
                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\" with updated background color.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
