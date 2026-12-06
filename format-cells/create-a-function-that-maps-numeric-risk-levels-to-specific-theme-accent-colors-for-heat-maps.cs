// Title: Map numeric risk levels to Excel theme accent colors and apply a heat‑map style using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# map risk level integer to ThemeColor accent for heat map | Create a risk heat map in Excel by applying theme accent colors with Aspose.Cells | C# code to color cells based on risk level values using ThemeColor in Aspose.Cells | Apply solid fill theme colors to a range of cells for a risk heat map in Aspose.Cells .NET | Clamp risk level values and style Excel cells with ThemeColor in Aspose.Cells
// Tags: risk level theme accent mapping Aspose.Cells | solid fill theme color styling Aspose.Cells | heat map cell formatting using ThemeColor .NET | numeric value clamping for Excel heat map Aspose.Cells | apply risk heat map to cell range Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace HeatMapRiskLevelDemo
{
    // The example defines a GetRiskLevelThemeColor method that clamps a risk level (0‑5) and returns a ThemeColor based on the corresponding Accent1‑Accent6 theme color. ApplyRiskHeatMap iterates over a specified cell range, reads numeric risk values, creates a solid‑fill style using the mapped ThemeColor, and applies the style to each cell, producing a visual risk heat map that is saved as an Excel workbook.
    class Program
    {
        /// <param name="workbook">The workbook whose theme will be used.</param>
        /// <param name="riskLevel">An integer risk level (0 = lowest, 5 = highest).</param>
        /// <returns>A ThemeColor instance representing the mapped accent color.</returns>
        private static ThemeColor GetRiskLevelThemeColor(Workbook workbook, int riskLevel)
        {
            // Clamp the risk level to the supported range.
            if (riskLevel < 0) riskLevel = 0;
            if (riskLevel > 5) riskLevel = 5;

            // Map each level to a corresponding ThemeColorType accent.
            ThemeColorType accentType = riskLevel switch
            {
                0 => ThemeColorType.Accent1,
                1 => ThemeColorType.Accent2,
                2 => ThemeColorType.Accent3,
                3 => ThemeColorType.Accent4,
                4 => ThemeColorType.Accent5,
                5 => ThemeColorType.Accent6,
                _ => ThemeColorType.Accent1 // fallback, should never hit due to clamping
            };

            // No tint is applied (0.0) – you could adjust this if you want lighter/darker shades.
            return new ThemeColor(accentType, 0.0);
        }

        /// <summary>
        /// Applies a heat‑map style to a range of cells based on numeric risk values.
        /// </summary>
        /// <param name="cells">The Cells collection containing the data.</param>
        /// <param name="startRow">Zero‑based start row index.</param>
        /// <param name="startColumn">Zero‑based start column index.</param>
        /// <param name="rowCount">Number of rows to process.</param>
        /// <param name="colCount">Number of columns to process.</param>
        /// <param name="workbook">Workbook instance (required for theme colors).</param>
        private static void ApplyRiskHeatMap(Cells cells, int startRow, int startColumn, int rowCount, int colCount, Workbook workbook)
        {
            for (int r = startRow; r < startRow + rowCount; r++)
            {
                for (int c = startColumn; c < startColumn + colCount; c++)
                {
                    Cell cell = cells[r, c];
                    // Expect numeric values; ignore non‑numeric cells.
                    if (cell.Type == CellValueType.IsNumeric)
                    {
                        int riskLevel = Convert.ToInt32(cell.IntValue);
                        ThemeColor themeColor = GetRiskLevelThemeColor(workbook, riskLevel);

                        // Create a style (or reuse a cached one) and apply the theme color.
                        Style style = workbook.CreateStyle();
                        style.Pattern = BackgroundType.Solid;
                        style.ForegroundThemeColor = themeColor; // foreground is the fill color for solid pattern
                        style.ForegroundColor = Color.Empty; // ensure theme color is used
                        cell.SetStyle(style);
                    }
                }
            }
        }

        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Populate sample risk data (values 0‑5).
                // Header
                cells["A1"].PutValue("Item");
                cells["B1"].PutValue("Risk Level (0‑5)");

                // Sample rows
                string[] items = { "Server A", "Server B", "Database C", "Application D", "Network E" };
                int[] risks = { 0, 2, 4, 5, 1 };

                for (int i = 0; i < items.Length; i++)
                {
                    cells[i + 2, 0].PutValue(items[i]);          // Column A
                    cells[i + 2, 1].PutValue(risks[i]);          // Column B
                }

                // 3. Apply the heat‑map styling to the risk column (B2:B6).
                ApplyRiskHeatMap(cells, startRow: 1, startColumn: 1, rowCount: items.Length, colCount: 1, workbook: workbook);

                // 4. Auto‑fit columns for better appearance.
                worksheet.AutoFitColumns();

                // 5. Save the workbook.
                string outputPath = "RiskHeatMapDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the heat map:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
