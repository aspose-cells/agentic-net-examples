// Title: Set sparkline chart area background to workbook theme accent color using Aspose.Cells for .NET (C#)
// Common Searches: how to change sparkline background color to match workbook theme in Aspose.Cells C# | Aspose.Cells C# apply solid fill to cell that hosts a sparkline | using GetThemeColor to style sparkline series in .NET | example of setting sparkline series color from workbook theme with Aspose.Cells | C# code to set cell shading for sparkline location in an Excel file
// Tags: sparkline group seriescolor theme accent | cell shading solid fill Aspose.Cells | apply workbook theme color to sparkline | C# set sparkline background color | Aspose.Cells GetThemeColor usage

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineBackgroundColorDemo
{
    // The example creates a new workbook, adds a column sparkline based on cells A1:A5, retrieves the workbook's Accent1 theme color via GetThemeColor, assigns that color to the sparkline series, and applies the same solid fill to the cell containing the sparkline to simulate a chart‑area background. The workbook is saved as SparklineWithThemeBackground.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the sparkline
                worksheet.Cells["A1"].PutValue(5);
                worksheet.Cells["A2"].PutValue(8);
                worksheet.Cells["A3"].PutValue(3);
                worksheet.Cells["A4"].PutValue(7);
                worksheet.Cells["A5"].PutValue(6);

                // Define the data range for the sparkline (A1:A5)
                CellArea dataRange = new CellArea
                {
                    StartRow = 0,
                    EndRow = 4,
                    StartColumn = 0,
                    EndColumn = 0
                };

                // Define where the sparkline will be displayed (B1)
                CellArea locationRange = new CellArea
                {
                    StartRow = 0,
                    EndRow = 0,
                    StartColumn = 1,
                    EndColumn = 1
                };

                // Add a sparkline group of type Column
                int sparklineGroupIndex = worksheet.SparklineGroups.Add(
                    SparklineType.Column,
                    "A1:A5",          // data range as string
                    false,            // ignore hidden rows/columns
                    locationRange);   // where the sparkline appears

                // Retrieve the created sparkline group
                SparklineGroup sparklineGroup = worksheet.SparklineGroups[sparklineGroupIndex];

                // ------------------------------------------------------------
                // 1. Obtain a theme color from the workbook (e.g., Accent1)
                // ------------------------------------------------------------
                Color themeAccentColor = workbook.GetThemeColor(ThemeColorType.Accent1);

                // ------------------------------------------------------------
                // 2. Apply the theme color to the sparkline series
                // ------------------------------------------------------------
                CellsColor seriesColor = workbook.CreateCellsColor();
                seriesColor.Color = themeAccentColor;
                sparklineGroup.SeriesColor = seriesColor;

                // ------------------------------------------------------------
                // 3. Apply the same theme color as the background of the cell
                //    that hosts the sparkline (to simulate chart area background)
                // ------------------------------------------------------------
                Style backgroundStyle = workbook.CreateStyle();
                backgroundStyle.ForegroundColor = themeAccentColor;
                backgroundStyle.Pattern = BackgroundType.Solid;

                // StyleFlag indicates which style attributes to apply
                StyleFlag styleFlag = new StyleFlag();
                styleFlag.CellShading = true; // Apply fill to the cell

                // Apply the style to the location cell (B1)
                worksheet.Cells[locationRange.StartRow, locationRange.StartColumn].SetStyle(backgroundStyle, styleFlag);

                // ------------------------------------------------------------
                // Optional: Demonstrate that the theme color matches the workbook's theme
                // ------------------------------------------------------------
                Console.WriteLine($"Applied theme accent color (ARGB): {themeAccentColor.ToArgb():X8}");

                // Save the workbook
                string outputPath = "SparklineWithThemeBackground.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
