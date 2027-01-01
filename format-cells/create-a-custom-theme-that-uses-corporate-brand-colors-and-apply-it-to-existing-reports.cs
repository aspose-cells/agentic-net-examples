// Title: Apply a custom corporate color theme to existing Excel workbooks using Aspose.Cells for .NET
// Common Searches: how to apply a custom corporate theme to an existing Excel file with Aspose.Cells C# | Aspose.Cells set workbook custom theme using brand color palette | change default style font color to an accent color in Aspose.Cells .NET | style header row with theme accent colors in an Aspose.Cells workbook | save themed Excel workbook as a new file using Aspose.Cells C#
// Tags: Workbook.CustomTheme with brand color array | apply custom theme to Excel workbook Aspose.Cells | set default style font ThemeColor Accent1 Aspose.Cells | header row ThemeColor styling Aspose.Cells | save workbook as Xlsx after theming Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

// The sample loads each specified Excel file, defines a 12‑color corporate palette, creates a custom theme named "CorporateBrandTheme" with Workbook.CustomTheme, updates the workbook's default style to use an accent font color, formats the first worksheet's header row using accent theme colors, and saves the result as a new Xlsx file with a "_Themed" suffix.
class Program
{
    static void Main(string[] args)
    {
        // Verify that at least one Excel file path is supplied.
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program.exe <inputExcel1> [<inputExcel2> ...]");
            return;
        }

        // --------------------------------------------------------------------
        // Define the corporate brand colors. The array must contain exactly 12
        // colors in the order required by Workbook.CustomTheme:
        // 0-Background1, 1-Text1, 2-Background2, 3-Text2,
        // 4-Accent1, 5-Accent2, 6-Accent3, 7-Accent4,
        // 8-Accent5, 9-Accent6, 10-Hyperlink, 11-FollowedHyperlink
        // --------------------------------------------------------------------
        Color[] corporateColors = new Color[]
        {
            Color.FromArgb(255, 255, 255), // Background1 (white)
            Color.FromArgb(0, 0, 0),       // Text1 (black)
            Color.FromArgb(240, 240, 240), // Background2 (light gray)
            Color.FromArgb(80, 80, 80),    // Text2 (dark gray)
            Color.FromArgb(0, 120, 215),   // Accent1 (primary brand blue)
            Color.FromArgb(0, 153, 0),     // Accent2 (secondary green)
            Color.FromArgb(255, 185, 0),   // Accent3 (accent orange)
            Color.FromArgb(255, 0, 0),     // Accent4 (accent red)
            Color.FromArgb(112, 48, 160),  // Accent5 (purple)
            Color.FromArgb(0, 153, 153),   // Accent6 (teal)
            Color.FromArgb(0, 0, 255),     // Hyperlink (blue)
            Color.FromArgb(128, 0, 128)    // Followed Hyperlink (purple)
        };

        foreach (string inputPath in args)
        {
            try
            {
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"File not found: {inputPath}");
                    continue;
                }

                // Load the existing workbook.
                Workbook workbook = new Workbook(inputPath);

                // Apply the custom corporate theme.
                const string themeName = "CorporateBrandTheme";
                workbook.CustomTheme(themeName, corporateColors);
                Console.WriteLine($"Applied custom theme '{themeName}' to {Path.GetFileName(inputPath)}");

                // ----------------------------------------------------------------
                // Optionally adjust the default style to use one of the accent
                // colors as the default font color.
                // ----------------------------------------------------------------
                Style defaultStyle = workbook.DefaultStyle;
                defaultStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
                defaultStyle.Font.Size = 11;
                workbook.DefaultStyle = defaultStyle;

                // ----------------------------------------------------------------
                // Demonstrate theme usage by styling the first row (assumed header).
                // ----------------------------------------------------------------
                Worksheet ws = workbook.Worksheets[0];
                int lastColumn = ws.Cells.MaxColumn;
                for (int col = 0; col <= lastColumn; col++)
                {
                    Cell headerCell = ws.Cells[0, col];
                    Style headerStyle = workbook.CreateStyle();

                    // Font uses Accent2 (e.g., secondary brand color)
                    headerStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent2, 0);
                    headerStyle.Font.IsBold = true;

                    // Background uses Accent1 with a slight tint.
                    headerStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.2);
                    headerStyle.Pattern = BackgroundType.Solid;

                    headerCell.SetStyle(headerStyle);
                }

                // Save the themed workbook next to the original file.
                string directory = Path.GetDirectoryName(inputPath);
                string fileNameWithoutExt = Path.GetFileNameWithoutExtension(inputPath);
                string outputPath = Path.Combine(directory, $"{fileNameWithoutExt}_Themed.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Saved themed workbook to {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing '{inputPath}': {ex.Message}");
            }
        }
    }
}
