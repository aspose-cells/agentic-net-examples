// Title: Generate an Excel file that visualizes every Aspose.Cells ThemeColorType as a colored cell grid using C#
// Common Searches: C# code to create a grid of theme colors in an Excel workbook with Aspose.Cells | How to list all ThemeColorType values and display their colors in Excel using Aspose.Cells | Aspose.Cells example for previewing theme palette colors in a worksheet | Create a color swatch sheet for Excel theme colors with Aspose.Cells .NET | Generate a ThemeColor preview spreadsheet programmatically in C#
// Tags: Aspose.Cells ThemeColorType visualization | C# generate theme color swatch Excel | Aspose.Cells create colored cell grid | Excel theme palette preview Aspose.Cells | auto-fit columns Aspose.Cells style

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing; // For ThemeColorType enum

namespace ThemeColorPreview
{
    // The sample creates a new workbook, iterates through every ThemeColorType enum, retrieves each theme color, writes the enum name into a cell, applies a solid background style with the retrieved color, arranges the cells in a four‑column grid, auto‑fits the columns for clear visibility, and saves the worksheet as ThemeColorsPreview.xlsx, handling any runtime exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Retrieve all theme color types defined in the enum
                ThemeColorType[] themeTypes = (ThemeColorType[])Enum.GetValues(typeof(ThemeColorType));
                if (themeTypes.Length == 0)
                {
                    Console.WriteLine("No theme colors are available.");
                    return;
                }

                // Determine grid dimensions (e.g., 4 columns)
                const int columns = 4;
                int rows = (int)Math.Ceiling(themeTypes.Length / (double)columns);

                // Create a base style for cells (solid background)
                Style baseStyle = workbook.CreateStyle();
                baseStyle.Pattern = BackgroundType.Solid;

                // Populate the grid with theme colors
                for (int i = 0; i < themeTypes.Length; i++)
                {
                    int row = i / columns;
                    int col = i % columns;

                    ThemeColorType type = themeTypes[i];
                    // Get the actual color for the current theme type
                    Color color = workbook.GetThemeColor(type);

                    // Create a new style instance and copy base style settings
                    Style cellStyle = workbook.CreateStyle();
                    cellStyle.Copy(baseStyle);
                    cellStyle.ForegroundColor = color;

                    // Write the enum name into the cell
                    Cell cell = sheet.Cells[row, col];
                    cell.PutValue(type.ToString());

                    // Apply the style to the cell
                    cell.SetStyle(cellStyle);
                }

                // Adjust column widths for better visibility
                for (int c = 0; c < columns; c++)
                {
                    sheet.AutoFitColumn(c);
                }

                // Save the workbook
                string outputPath = "ThemeColorsPreview.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Theme color preview generated successfully: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while generating the theme color preview: {ex.Message}");
            }
        }
    }
}
