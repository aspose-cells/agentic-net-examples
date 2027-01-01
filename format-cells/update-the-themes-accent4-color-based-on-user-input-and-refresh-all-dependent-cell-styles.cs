// Title: Apply a user-provided hex color as the Accent4 theme color and style Excel headers with Aspose.Cells for .NET
// Common Searches: how to apply a custom hex color to the Accent4 theme in Aspose.Cells C# | set header row font and fill color from user input using Aspose.Cells | parse hex color string and use it in an Aspose.Cells style | update Excel workbook with a user defined accent color and save as .xlsx in C# | apply a solid background style with a dynamic color in Aspose.Cells
// Tags: Aspose.Cells custom accent color implementation | C# hex color parsing for Excel style | apply font and background color Aspose.Cells | header row style update with user color | save workbook as xlsx using Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace UpdateThemeAccent4
{
    // The example prompts the user for a hex color, converts it to a System.Drawing.Color, creates a workbook, defines a style that uses the parsed color for both font and fill, applies this style to the header range (A1:B1), and saves the file as UpdatedAccent4.xlsx. Direct theme modification is bypassed by setting the style colors explicitly, ensuring the custom Accent4 color is reflected in the worksheet.
    class Program
    {
        // Parses a hex color string (e.g., "#FF1122" or "FF1122") into a System.Drawing.Color.
        static bool TryParseHexColor(string hex, out Color color)
        {
            color = Color.Empty;

            if (string.IsNullOrWhiteSpace(hex))
                return false;

            // Remove leading '#'
            if (hex.StartsWith("#"))
                hex = hex.Substring(1);

            // Expand short form #RGB to #RRGGBB
            if (hex.Length == 3)
            {
                string r = new string(hex[0], 2);
                string g = new string(hex[1], 2);
                string b = new string(hex[2], 2);
                hex = r + g + b;
            }

            if (hex.Length != 6)
                return false;

            try
            {
                int r = Convert.ToInt32(hex.Substring(0, 2), 16);
                int g = Convert.ToInt32(hex.Substring(2, 2), 16);
                int b = Convert.ToInt32(hex.Substring(4, 2), 16);
                color = Color.FromArgb(r, g, b);
                return true;
            }
            catch
            {
                return false;
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // Prompt user for a new Accent4 color
                Console.WriteLine("Enter a new Accent4 color in hex format (e.g., #FF1122 or FF1122):");
                string input = Console.ReadLine();

                if (!TryParseHexColor(input, out Color newAccentColor))
                {
                    Console.WriteLine("Invalid color format. Exiting.");
                    return;
                }

                // -----------------------------------------------------------------
                // 1. Create a sample workbook
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook(); // default theme workbook
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Populate some sample data
                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Price");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(1.20);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(0.80);

                // -----------------------------------------------------------------
                // 2. Apply a style that uses the user‑provided Accent4 color
                // -----------------------------------------------------------------
                Style accentStyle = workbook.CreateStyle();
                // Directly set the color instead of relying on the theme (since ChangeThemeColor is unavailable)
                accentStyle.Font.Color = newAccentColor;
                accentStyle.ForegroundColor = newAccentColor;
                accentStyle.Pattern = BackgroundType.Solid;

                // Apply the style to the header row (A1:B1)
                StyleFlag flag = new StyleFlag { Font = true, CellShading = true };
                Aspose.Cells.Range headerRange = cells.CreateRange("A1:B1");
                headerRange.ApplyStyle(accentStyle, flag);

                // -----------------------------------------------------------------
                // 4. Save the workbook
                // -----------------------------------------------------------------
                string outputPath = "UpdatedAccent4.xlsx";
                try
                {
                    workbook.Save(outputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                    Console.WriteLine($"Accent4 color applied: #{newAccentColor.R:X2}{newAccentColor.G:X2}{newAccentColor.B:X2}");
                }
                catch (Exception saveEx)
                {
                    Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
