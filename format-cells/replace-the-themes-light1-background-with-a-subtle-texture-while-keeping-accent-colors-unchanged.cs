// Title: How to replace the Light1 (Background1) theme color with a subtle gray texture in an Excel workbook using Aspose.Cells for .NET while keeping accent colors unchanged
// Common Searches: Aspose.Cells C# replace Light1 theme background with custom color | set texture-like background for cells using Background1 theme in .NET | preserve accent theme colors when changing workbook background in Aspose.Cells | apply solid gray fill to cells that use Background1 theme in C# | change theme background color without affecting accent colors Aspose.Cells | modify Light1 theme background to subtle texture in generated Excel file
// Tags: BackgroundThemeColor manipulation Aspose.Cells | solid pattern assignment for theme cells C# | custom cell background color while keeping theme accents | theme-based styling of Excel cells Aspose.Cells | replace Background1 theme color with custom RGB

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a workbook, fills it with data, applies a style that uses the Light1 (Background1) theme color, then scans all used cells and swaps any Background1 theme reference for a solid light‑gray fill that mimics a subtle texture, ensuring that accent theme colors remain untouched, and finally saves the file as an .xlsx document.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Get the first worksheet and its cells collection.
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate sample data.
            for (int row = 0; row < 10; row++)
            {
                for (int col = 0; col < 5; col++)
                {
                    cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Create a style that uses the Light1 (Background1) theme color.
            Style light1Style = workbook.CreateStyle();
            light1Style.Pattern = BackgroundType.Solid;
            light1Style.BackgroundThemeColor = new ThemeColor(ThemeColorType.Background1, 0);

            // Apply the Light1 style to all used cells.
            int maxRow = cells.MaxDataRow;      // highest row index containing data
            int maxCol = cells.MaxDataColumn;   // highest column index containing data
            for (int r = 0; r <= maxRow; r++)
            {
                for (int c = 0; c <= maxCol; c++)
                {
                    cells[r, c].SetStyle(light1Style);
                }
            }

            // -------------------------------------------------------------------------
            // Replace the Light1 background with a subtle texture-like color while
            // keeping accent colors unchanged.
            // -------------------------------------------------------------------------

            // Define a subtle color to simulate a texture background.
            Color subtleTextureColor = Color.FromArgb(240, 240, 240); // light gray

            // Iterate through all used cells and modify those that use Background1.
            for (int row = 0; row <= maxRow; row++)
            {
                for (int col = 0; col <= maxCol; col++)
                {
                    Cell cell = cells[row, col];
                    Style currentStyle = cell.GetStyle();

                    ThemeColor bgTheme = currentStyle.BackgroundThemeColor;
                    if (bgTheme != null && bgTheme.ColorType == ThemeColorType.Background1)
                    {
                        // Change the pattern to solid and set a subtle color.
                        currentStyle.Pattern = BackgroundType.Solid;
                        currentStyle.BackgroundColor = subtleTextureColor;

                        // Keep the original theme reference (accent colors remain untouched).
                        cell.SetStyle(currentStyle);
                    }
                }
            }

            // Save the modified workbook.
            const string outputPath = "Workbook_With_Texture_Background.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
