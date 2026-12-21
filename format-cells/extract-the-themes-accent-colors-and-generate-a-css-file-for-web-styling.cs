// Title: Generate a CSS stylesheet of Excel theme accent colors with Aspose.Cells for .NET (C#)
// Common Searches: how to extract Excel theme accent colors with Aspose.Cells in C# | create a CSS file from workbook theme colors using Aspose.Cells | Aspose.Cells GetThemeColor example for generating CSS classes | C# program to write Excel theme colors to a .css stylesheet | extract six accent colors from an Excel file and output as CSS
// Tags: Aspose.Cells GetThemeColor API usage | generate CSS stylesheet from Excel theme palette | C# extract workbook accent colors | write theme colors to .css file programmatically | theme-accent CSS class generation with Aspose.Cells

using System;
using System.IO;
using System.Drawing;
using Aspose.Cells;

namespace ThemeColorCssGenerator
{
    // This C# utility loads an Excel workbook with Aspose.Cells, retrieves the six theme accent colors via Workbook.GetThemeColor, converts each to a hex string, builds corresponding .theme-accentN CSS classes, and writes the resulting stylesheet to a specified .css file.
    class Program
    {
        /// <param name="args">
        /// args[0] (optional) – Path to the source Excel workbook.
        /// args[1] (optional) – Path where the CSS file will be saved.
        /// </param>
        static void Main(string[] args)
        {
            // Determine input and output paths
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";
            string cssOutputPath = args.Length > 1 ? args[1] : "theme-colors.css";

            // Validate workbook file existence
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: Workbook file not found at '{workbookPath}'.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Prepare CSS content
                var cssBuilder = new System.Text.StringBuilder();
                cssBuilder.AppendLine("/* Theme accent colors generated from " + Path.GetFileName(workbookPath) + " */");
                cssBuilder.AppendLine();

                // ThemeColorType values for the six accent colors
                ThemeColorType[] accentTypes = new ThemeColorType[]
                {
                    ThemeColorType.Accent1,
                    ThemeColorType.Accent2,
                    ThemeColorType.Accent3,
                    ThemeColorType.Accent4,
                    ThemeColorType.Accent5,
                    ThemeColorType.Accent6
                };

                // Extract each accent color and write a CSS class
                for (int i = 0; i < accentTypes.Length; i++)
                {
                    ThemeColorType type = accentTypes[i];
                    Color color = workbook.GetThemeColor(type);
                    string hex = ColorTranslator.ToHtml(color); // Returns "#RRGGBB"

                    // Example CSS class: .theme-accent1 { color: #RRGGBB; }
                    string className = $"theme-accent{i + 1}";
                    cssBuilder.AppendLine($".{className} {{");
                    cssBuilder.AppendLine($"    color: {hex};");
                    cssBuilder.AppendLine("}");
                    cssBuilder.AppendLine();
                }

                // Write CSS to file
                File.WriteAllText(cssOutputPath, cssBuilder.ToString());

                Console.WriteLine($"CSS file successfully generated at '{cssOutputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Environment.Exit(1);
            }
        }
    }
}
