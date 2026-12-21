// Title: Assign Excel cell background colors from business status using Aspose.Cells ThemeColor in C#
// Common Searches: Aspose.Cells C# set cell background theme color based on string value | How to apply theme accent fill to Excel cells according to status in C# | C# map business status to ThemeColor for cell styling with Aspose.Cells | Using ThemeColor constructor to color Excel rows by status in Aspose.Cells | Create conditional theme color fill without Excel conditional formatting using Aspose.Cells
// Tags: Aspose.Cells theme accent fill C# | map status to ThemeColor Aspose.Cells | cell background theme color based on value | ThemeColor constructor usage Aspose.Cells | Excel workbook styling by business status

using System;
using System.Collections.Generic;
using Aspose.Cells;
using System.Drawing;

namespace BusinessStatusColorMapping
{
    // The example defines a GetThemeColor method that maps business status strings (Open, Closed, Pending, Cancelled) to specific ThemeColor objects using theme accent types. It creates a workbook, writes sample statuses into column A, then iterates through the cells, builds a solid fill style, sets the ForegroundThemeColor via GetThemeColor, applies the style to each cell, and saves the file as BusinessStatusThemeColors.xlsx.
    class Program
    {
        /// <param name="status">The business status value (e.g., "Open", "Closed", "Pending").</param>
        /// <returns>A ThemeColor representing the accent color for the given status.</returns>
        private static ThemeColor GetThemeColor(string status)
        {
            // Define the mapping between status values and theme accent colors.
            // ThemeColor constructor: new ThemeColor(ThemeColorType type, double tint)
            // Tint range: -1.0 (darkest) to 1.0 (lightest). 0.0 is the base accent color.
            var map = new Dictionary<string, ThemeColor>(StringComparer.OrdinalIgnoreCase)
            {
                { "Open",    new ThemeColor(ThemeColorType.Accent1, 0.0) },   // Base Accent1
                { "Closed",  new ThemeColor(ThemeColorType.Accent2, 0.0) },   // Base Accent2
                { "Pending", new ThemeColor(ThemeColorType.Accent3, 0.0) },   // Base Accent3
                { "Cancelled", new ThemeColor(ThemeColorType.Accent4, 0.0) } // Base Accent4
            };

            // Return the mapped ThemeColor or a default (Accent5) if the status is unknown.
            if (map.TryGetValue(status, out ThemeColor themeColor))
                return themeColor;

            return new ThemeColor(ThemeColorType.Accent5, 0.0);
        }

        static void Main(string[] args)
        {
            // Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Sample data: business statuses in column A.
            string[] statuses = { "Open", "Closed", "Pending", "Cancelled", "Unknown" };
            for (int i = 0; i < statuses.Length; i++)
            {
                cells[i, 0].PutValue(statuses[i]); // Column A
            }

            // Apply theme accent fill based on status.
            for (int i = 0; i < statuses.Length; i++)
            {
                string status = cells[i, 0].StringValue;

                // Create a new style for the cell.
                Style style = workbook.CreateStyle();

                // Use solid fill pattern.
                style.Pattern = BackgroundType.Solid;

                // Set the foreground theme color according to the status.
                style.ForegroundThemeColor = GetThemeColor(status);

                // Apply the style to the same cell (or another cell if desired).
                cells[i, 0].SetStyle(style);
            }

            // Save the workbook to demonstrate the result.
            string outputPath = "BusinessStatusThemeColors.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
    }
}
