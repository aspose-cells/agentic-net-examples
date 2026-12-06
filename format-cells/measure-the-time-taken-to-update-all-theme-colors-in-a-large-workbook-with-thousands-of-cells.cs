// Title: How to measure the performance of updating all theme colors in a large Excel workbook using Aspose.Cells for .NET
// Common Searches: C# benchmark Workbook.SetThemeColor execution time for a 100,000‑cell Excel file | measure performance of changing all ThemeColorType values with Aspose.Cells | how long does updating theme colors take on a large workbook in .NET | Aspose.Cells timing test for theme color updates in a massive worksheet | profile theme color change latency in an Excel workbook using C#
// Tags: Aspose.Cells SetThemeColor performance | benchmark large workbook theme updates .NET | Excel theme color latency measurement C# | performance testing Workbook.SetThemeColor | theme color change timing Aspose.Cells

using System;
using System.Diagnostics;
using System.Drawing;
using Aspose.Cells;

// The example creates a 5,000‑row by 20‑column workbook, applies a style that uses theme colors, then uses a Stopwatch to time how long it takes to update every ThemeColorType with Workbook.SetThemeColor to a random color, and finally saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Path to the output workbook
            const string outputPath = "ThemeUpdatePerformance.xlsx";

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Populate a large number of cells (e.g., 5,000 rows × 20 columns = 100,000 cells)
            const int totalRows = 5000;
            const int totalCols = 20;

            Console.WriteLine($"Populating {totalRows * totalCols} cells...");
            for (int row = 0; row < totalRows; row++)
            {
                for (int col = 0; col < totalCols; col++)
                {
                    cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Create a style that uses theme colors so that the change is visible
            Style baseStyle = workbook.CreateStyle();
            baseStyle.Pattern = BackgroundType.Solid;
            baseStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
            baseStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0);

            // Apply the style to the whole used range
            Aspose.Cells.Range usedRange = cells.MaxDisplayRange;
            StyleFlag flag = new StyleFlag { All = true };
            usedRange.ApplyStyle(baseStyle, flag);

            // Prepare a list of all ThemeColorType values
            ThemeColorType[] themeTypes = (ThemeColorType[])Enum.GetValues(typeof(ThemeColorType));

            // Start timing the theme color updates
            Stopwatch sw = Stopwatch.StartNew();

            // Update each theme color to a new random color
            Random rnd = new Random();
            foreach (ThemeColorType type in themeTypes)
            {
                // Generate a random color
                Color newColor = Color.FromArgb(rnd.Next(256), rnd.Next(256), rnd.Next(256));

                // Apply the new theme color
                workbook.SetThemeColor(type, newColor);
            }

            sw.Stop();

            Console.WriteLine($"Time taken to update all {themeTypes.Length} theme colors: {sw.Elapsed.TotalMilliseconds} ms");

            // Save the workbook to verify that the theme changes are applied
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}
