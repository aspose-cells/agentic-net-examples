// Title: Measure execution time for updating foreground and background theme colors of all cells in a large Excel workbook with Aspose.Cells for .NET
// Common Searches: how long does it take to change theme colors for every cell using Aspose.Cells C# | benchmark bulk cell style updates with theme colors in Aspose.Cells | performance test updating ForegroundThemeColor and BackgroundThemeColor in a large workbook | measure time for applying solid background pattern to 100,000 cells with Aspose.Cells | C# timing code for changing theme colors across all cells in Excel
// Tags: bulk theme color update Aspose.Cells | cell style performance measurement .NET | updating ForegroundThemeColor BackgroundThemeColor Aspose.Cells | large workbook style modification timing | stopwatch benchmark Aspose.Cells cell styling

using System;
using System.Diagnostics;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ThemeColorPerformanceTest
{
    // The example creates a 5,000‑row by 20‑column workbook (100,000 cells), fills each cell with sample text, defines new Accent1 and Accent2 theme colors, and uses a Stopwatch to time a nested loop that retrieves each cell's style, sets ForegroundThemeColor and BackgroundThemeColor, forces a solid background pattern, and reapplies the style. After processing, it outputs the elapsed seconds and saves the workbook as ThemeColorUpdateResult.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Parameters for the large workbook
            const int totalRows = 5000;      // Adjust to create "thousands of cells"
            const int totalColumns = 20;    // 5000 * 20 = 100,000 cells

            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Populate the worksheet with sample data
            Console.WriteLine("Populating workbook with sample data...");
            for (int row = 0; row < totalRows; row++)
            {
                for (int col = 0; col < totalColumns; col++)
                {
                    cells[row, col].PutValue($"R{row + 1}C{col + 1}");
                }
            }

            // Prepare a ThemeColor that will be applied to every cell
            ThemeColor newForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.0);
            ThemeColor newBackgroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0.0);

            // Measure the time taken to update all theme colors
            Console.WriteLine("Starting theme color update...");
            Stopwatch sw = Stopwatch.StartNew();

            // Iterate through all used cells and update their styles
            for (int row = 0; row < totalRows; row++)
            {
                for (int col = 0; col < totalColumns; col++)
                {
                    // Retrieve the current style
                    Style style = cells[row, col].GetStyle();

                    // Apply the new theme colors
                    style.ForegroundThemeColor = newForegroundThemeColor;
                    style.BackgroundThemeColor = newBackgroundThemeColor;

                    // Ensure the background pattern is solid so the background color is visible
                    style.Pattern = BackgroundType.Solid;

                    // Set the modified style back to the cell
                    cells[row, col].SetStyle(style);
                }
            }

            sw.Stop();
            Console.WriteLine($"Theme color update completed in {sw.Elapsed.TotalSeconds:F3} seconds.");

            // Optionally save the workbook to verify the result (can be omitted for pure timing)
            string outputPath = "ThemeColorUpdateResult.xlsx";
            try
            {
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}
