// Title: C# example: verify that a pivot table cell background automatically reflects a changed workbook Accent1 theme color using Aspose.Cells
// Common Searches: how to check if a pivot table style updates after changing the workbook theme with Aspose.Cells in C# | Aspose.Cells C# set Accent1 theme color and validate pivot cell background | refresh pivot cache to apply new theme colors in Aspose.Cells .NET | retrieve pivot table cell ThemeColor and compare with workbook accent color using Aspose.Cells | example of confirming workbook theme change impacts pivot table styling in C#
// Tags: Aspose.Cells pivot table theme color update | C# set workbook accent color | pivot cache refresh after theme change | Aspose.Cells GetThemeColor usage | validate pivot cell background theme color

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace PivotThemeValidation
{
    // The sample creates a workbook with sample data, adds a pivot table, saves the file, captures the pivot data cell's style before changing the theme, updates the workbook's Accent1 color to red via SetThemeColor, refreshes the pivot cache, captures the cell's style again, compares the background color to the new Accent1 value, and saves the workbook after the theme change.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for output files
                const string beforePath = "PivotThemeBefore.xlsx";
                const string afterPath = "PivotThemeAfter.xlsx";

                // 1. Create a new workbook and populate sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Header
                cells["A1"].PutValue("Category");
                cells["B1"].PutValue("Value");

                // Sample rows
                string[] categories = { "A", "B", "C", "A", "B", "C" };
                double[] values = { 10, 20, 30, 15, 25, 35 };

                for (int i = 0; i < categories.Length; i++)
                {
                    cells[i + 2, 0].PutValue(categories[i]); // Column A
                    cells[i + 2, 1].PutValue(values[i]);    // Column B
                }

                // 2. Add a pivot table based on the data range A1:B7
                string sourceRange = "A1:B7";
                int destRow = 2;    // D3 (zero‑based)
                int destColumn = 3; // column D

                // Create options (no Name property in current API)
                PivotTableCreateOptions options = new PivotTableCreateOptions();

                // Add pivot table – the method returns a PivotTable object in recent API versions
                PivotTable pivotTable = sheet.PivotTables.Add(sourceRange, destRow, destColumn, options);

                // Configure pivot fields
                pivotTable.AddFieldToArea(PivotFieldType.Row, 0);   // Category as Row field
                pivotTable.AddFieldToArea(PivotFieldType.Data, 1);  // Value as Data field

                // Save the workbook before changing the theme
                workbook.Save(beforePath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved before theme change: {beforePath}");

                // 3. Capture a sample data cell from the pivot table to inspect its style
                // After the pivot is created, data starts at cell E4 (first data cell)
                Cell pivotDataCellBefore = sheet.Cells["E4"];
                Style styleBefore = pivotDataCellBefore.GetStyle();

                // Retrieve theme background info
                ThemeColor bgThemeBefore = styleBefore.BackgroundThemeColor;
                Color actualBgBefore = styleBefore.BackgroundColor;

                Console.WriteLine("\n--- BEFORE THEME UPDATE ---");
                if (bgThemeBefore != null)
                {
                    Console.WriteLine($"Pivot cell background ThemeColor Type: {bgThemeBefore.ColorType}");
                    Console.WriteLine($"Pivot cell background ThemeColor Tint: {bgThemeBefore.Tint}");
                    Console.WriteLine($"Resolved background Color (via workbook theme): {workbook.GetThemeColor(bgThemeBefore.ColorType)}");
                }
                else
                {
                    Console.WriteLine("Pivot cell does not use a theme background color.");
                }
                Console.WriteLine($"Actual background Color property: {actualBgBefore}");

                // 4. Update the workbook theme – change Accent1 to a distinct color (e.g., bright red)
                Color newAccent1 = Color.FromArgb(255, 0, 0); // Red
                workbook.SetThemeColor(ThemeColorType.Accent1, newAccent1);
                Console.WriteLine("\nTheme updated: Accent1 set to Red.");

                // 5. Refresh the pivot table to ensure it reflects any data changes (style refresh is automatic)
                pivotTable.PivotCache.Refresh();
                pivotTable.CalculateData();

                // 6. Capture the same pivot data cell after the theme change
                Cell pivotDataCellAfter = sheet.Cells["E4"];
                Style styleAfter = pivotDataCellAfter.GetStyle();

                ThemeColor bgThemeAfter = styleAfter.BackgroundThemeColor;
                Color actualBgAfter = styleAfter.BackgroundColor;

                Console.WriteLine("\n--- AFTER THEME UPDATE ---");
                if (bgThemeAfter != null)
                {
                    Console.WriteLine($"Pivot cell background ThemeColor Type: {bgThemeAfter.ColorType}");
                    Console.WriteLine($"Pivot cell background ThemeColor Tint: {bgThemeAfter.Tint}");
                    Console.WriteLine($"Resolved background Color (via workbook theme): {workbook.GetThemeColor(bgThemeAfter.ColorType)}");
                }
                else
                {
                    Console.WriteLine("Pivot cell does not use a theme background color.");
                }
                Console.WriteLine($"Actual background Color property: {actualBgAfter}");

                // 7. Validate that the pivot cell now reflects the new Accent1 color
                bool colorsMatch = actualBgAfter.ToArgb() == workbook.GetThemeColor(ThemeColorType.Accent1).ToArgb();
                Console.WriteLine($"\nValidation result: Pivot cell background matches updated Accent1? {colorsMatch}");

                // 8. Save the workbook after the theme change
                workbook.Save(afterPath, SaveFormat.Xlsx);
                Console.WriteLine($"\nWorkbook saved after theme change: {afterPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }

            Console.WriteLine("\nPress any key to exit.");
            Console.ReadKey();
        }
    }
}
