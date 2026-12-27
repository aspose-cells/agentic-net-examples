// Title: Export Excel workbook theme colors to a new worksheet using Aspose.Cells for .NET (C#)
// Common Searches: how to list all theme colors from an Excel file using Aspose.Cells in C# | C# Aspose.Cells write theme palette RGB hex codes to a new sheet | retrieve ThemeColorType enum values and export them to Excel with Aspose.Cells | create sample cells with theme color background using Aspose.Cells C# | auto-fit columns after exporting theme colors in Aspose.Cells
// Tags: theme colors worksheet export Aspose.Cells | write ThemeColorType RGB hex to Excel C# | sample cell background using theme color Aspose.Cells | auto-fit columns after data export Aspose.Cells | add ThemePalette sheet programmatically Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace ThemePaletteExport
{
    // The C# program loads an existing or new workbook, adds a worksheet named "ThemePalette", writes headers, iterates all ThemeColorType enum values, retrieves each theme color via GetThemeColor, records the enum name and its RGB hex code, creates a sample cell with the color as background, auto‑fits columns, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : null;
            string outputPath = args.Length > 1 ? args[1] : "ThemePaletteExport.xlsx";

            try
            {
                // Load an existing workbook or create a new one
                Workbook workbook = string.IsNullOrWhiteSpace(inputPath)
                    ? new Workbook()
                    : new Workbook(inputPath);

                // Add a new worksheet to hold the theme palette information
                int sheetIndex = workbook.Worksheets.Add();
                Worksheet paletteSheet = workbook.Worksheets[sheetIndex];
                paletteSheet.Name = "ThemePalette";

                // Header row
                Cells cells = paletteSheet.Cells;
                cells["A1"].PutValue("Theme Color Type");
                cells["B1"].PutValue("RGB Value");
                cells["C1"].PutValue("Sample");

                // Apply bold style to header
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;
                headerStyle.HorizontalAlignment = TextAlignmentType.Center;
                cells["A1"].SetStyle(headerStyle);
                cells["B1"].SetStyle(headerStyle);
                cells["C1"].SetStyle(headerStyle);

                // Iterate over all ThemeColorType enum values
                int row = 2;
                foreach (ThemeColorType type in Enum.GetValues(typeof(ThemeColorType)))
                {
                    // Retrieve the actual theme color as a System.Drawing.Color
                    Color themeColor = workbook.GetThemeColor(type);

                    // Write the enum name
                    cells[$"A{row}"].PutValue(type.ToString());

                    // Write the RGB representation
                    string rgb = $"#{themeColor.R:X2}{themeColor.G:X2}{themeColor.B:X2}";
                    cells[$"B{row}"].PutValue(rgb);

                    // Create a sample cell with the background set to the theme color
                    cells[$"C{row}"].PutValue("Sample");
                    Style sampleStyle = workbook.CreateStyle();
                    sampleStyle.ForegroundColor = themeColor;
                    sampleStyle.Pattern = BackgroundType.Solid;
                    cells[$"C{row}"].SetStyle(sampleStyle);

                    row++;
                }

                // Auto-fit columns for better readability
                paletteSheet.AutoFitColumns();

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Theme palette exported successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while exporting the theme palette:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
