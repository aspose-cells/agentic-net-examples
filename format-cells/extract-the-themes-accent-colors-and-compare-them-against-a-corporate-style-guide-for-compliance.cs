// Title: Extract Excel workbook theme accent colors and verify corporate style guide compliance using Aspose.Cells for .NET
// Common Searches: C# code to read Excel theme accent colors with Aspose.Cells | compare workbook theme colors to a corporate palette using Aspose.Cells | how to validate an Excel theme against a corporate style guide in .NET | Aspose.Cells GetThemeColor example for theme compliance checking | generate a theme compliance report for an Excel file in C#
// Tags: Aspose.Cells GetThemeColor API | Excel theme accent color extraction C# | theme color compliance verification Aspose.Cells | corporate palette validation Excel .NET | workbook theme comparison C#

using System;
using System.Collections.Generic;
using System.Drawing;
using Aspose.Cells;

namespace ThemeComplianceChecker
{
    // The sample loads an Excel workbook with Aspose.Cells, defines corporate accent colors, retrieves the six theme accent colors via Workbook.GetThemeColor, compares each actual color to the expected corporate value using RGB equality, and outputs a compliance report indicating which accents match or violate the style guide.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the Excel file to be checked.
        /// Optional args[1] – path to a CSV file containing corporate theme colors (not used in this example; colors are hard‑coded).
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ThemeComplianceChecker <excel-file-path>");
                return;
            }

            string excelPath = args[0];
            if (!System.IO.File.Exists(excelPath))
            {
                Console.WriteLine($"Error: File not found – {excelPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(excelPath);

                // Define corporate style guide accent colors (example values)
                // These should be replaced with the actual corporate colors.
                var corporateAccentColors = new Dictionary<ThemeColorType, Color>
                {
                    { ThemeColorType.Accent1, Color.FromArgb(0, 112, 192) },   // Corporate Blue
                    { ThemeColorType.Accent2, Color.FromArgb(255, 192, 0) },   // Corporate Gold
                    { ThemeColorType.Accent3, Color.FromArgb(112, 173, 71) },  // Corporate Green
                    { ThemeColorType.Accent4, Color.FromArgb(255, 0, 0) },     // Corporate Red
                    { ThemeColorType.Accent5, Color.FromArgb(191, 191, 191) }, // Corporate Gray
                    { ThemeColorType.Accent6, Color.FromArgb(0, 176, 80) }     // Corporate Lime
                };

                // Retrieve the workbook's theme accent colors
                var workbookAccentColors = new Dictionary<ThemeColorType, Color>();
                foreach (ThemeColorType accent in new[]
                {
                    ThemeColorType.Accent1,
                    ThemeColorType.Accent2,
                    ThemeColorType.Accent3,
                    ThemeColorType.Accent4,
                    ThemeColorType.Accent5,
                    ThemeColorType.Accent6
                })
                {
                    Color themeColor = workbook.GetThemeColor(accent);
                    workbookAccentColors[accent] = themeColor;
                }

                // Compare and report compliance
                Console.WriteLine($"Theme compliance report for \"{excelPath}\":");
                bool allCompliant = true;
                foreach (var kvp in corporateAccentColors)
                {
                    ThemeColorType accent = kvp.Key;
                    Color expected = kvp.Value;
                    Color actual = workbookAccentColors[accent];

                    bool match = ColorsAreEqual(expected, actual);
                    string status = match ? "COMPLIANT" : "NON‑COMPLIANT";

                    if (!match) allCompliant = false;

                    Console.WriteLine($"{accent}: Expected = {ColorToHex(expected)}, Actual = {ColorToHex(actual)} => {status}");
                }

                Console.WriteLine(allCompliant
                    ? "Result: The workbook theme fully complies with the corporate style guide."
                    : "Result: The workbook theme does NOT comply with the corporate style guide. See details above.");

                // Optionally, you could save a copy with a warning flag or modify the theme to match the guide.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Determines whether two System.Drawing.Color values are equal, ignoring alpha channel differences that are not significant for theme colors.
        /// </summary>
        private static bool ColorsAreEqual(Color a, Color b)
        {
            // Compare RGB components only; theme colors are opaque.
            return a.R == b.R && a.G == b.G && a.B == b.B;
        }

        /// <summary>
        /// Returns a hexadecimal string representation of a Color (e.g., #RRGGBB).
        /// </summary>
        private static string ColorToHex(Color color)
        {
            return $"#{color.R:X2}{color.G:X2}{color.B:X2}";
        }
    }
}
