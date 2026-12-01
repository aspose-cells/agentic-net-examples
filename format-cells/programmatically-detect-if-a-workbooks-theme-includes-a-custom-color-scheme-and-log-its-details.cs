// Title: How to Detect and Log a Custom Theme Color Scheme in an Excel Workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# check if Excel workbook uses a custom theme | C# code to list all theme colors from an Excel file with Aspose.Cells | Determine workbook theme name and colors using Aspose.Cells .NET | How to read theme color palette from an Excel workbook in C# | Identify non‑default Excel theme programmatically with Aspose.Cells
// Tags: Aspose.Cells custom theme detection | Aspose.Cells retrieve theme colors | C# read Excel theme palette | Aspose.Cells workbook theme inspection | log theme ARGB values Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace WorkbookThemeInspector
{
    // The example loads an Excel file with Aspose.Cells, reads the Workbook.Theme property to obtain the applied theme name, infers whether the theme is custom by comparing the name to the built‑in "Office" theme, and iterates through all ThemeColorType values using GetThemeColor to output each color's ARGB components and hexadecimal code, while handling missing files and runtime exceptions.
    class Program
    {
        /// <param name="args">
        /// Optional command‑line argument: path to the Excel file to inspect.
        /// If omitted, the program looks for "input.xlsx" in the executable's directory.
        /// </param>
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – \"{workbookPath}\"");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Retrieve the theme name. The Theme property returns the name of the applied theme.
                // For a default workbook this is typically "Office". A custom theme will have a different name.
                string themeName = workbook.Theme ?? "Unnamed";

                Console.WriteLine($"Workbook: {workbookPath}");
                Console.WriteLine($"Applied Theme Name: {themeName}");

                // Determine if the theme is custom.
                // Aspose.Cells does not expose a direct flag, so we infer it by checking the theme name.
                // Any name other than the built‑in "Office" (or empty) is treated as custom.
                bool isCustomTheme = !string.Equals(themeName, "Office", StringComparison.OrdinalIgnoreCase) &&
                                     !string.IsNullOrWhiteSpace(themeName);

                Console.WriteLine(isCustomTheme
                    ? "=> Detected a custom theme."
                    : "=> Using the default built‑in theme.");

                // Log all theme colors. The ThemeColorType enum defines the 12 theme slots.
                Console.WriteLine("\nTheme Colors:");
                foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
                {
                    // GetThemeColor returns a System.Drawing.Color for the specified type.
                    Color color = workbook.GetThemeColor(type);
                    Console.WriteLine($"  {type,-15}: ARGB({color.A}, {color.R}, {color.G}, {color.B})  Hex: #{color.ToArgb():X8}");
                }

                // If a custom theme was applied via Workbook.CustomTheme, the theme name will be the one supplied.
                // Optionally, you could compare the retrieved colors with a known default palette to be more certain.
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
