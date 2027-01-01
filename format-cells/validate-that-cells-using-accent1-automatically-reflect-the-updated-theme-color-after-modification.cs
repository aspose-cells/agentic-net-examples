using System;
using System.Drawing;
using Aspose.Cells;

namespace ThemeAccentValidation
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // 2. Apply a style that uses ThemeColor Accent1 to cell A1
                Style accentStyle = workbook.CreateStyle();
                // Use Accent1 with no tint (0)
                accentStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
                accentStyle.Pattern = BackgroundType.Solid; // Ensure the foreground color is visible
                Cell targetCell = cells["A1"];
                targetCell.PutValue("Accent1 Cell");
                targetCell.SetStyle(accentStyle);

                // 3. Capture the original theme color for Accent1
                Color originalAccentColor = workbook.GetThemeColor(ThemeColorType.Accent1);
                Console.WriteLine($"Original Accent1 Theme Color: {originalAccentColor}");

                // 4. Change the theme color for Accent1 to a distinct color (e.g., Red)
                Color newAccentColor = Color.Red;
                workbook.SetThemeColor(ThemeColorType.Accent1, newAccentColor);
                Console.WriteLine($"Theme Color Accent1 set to new value: {newAccentColor}");

                // 5. Retrieve the updated theme color and verify it matches the value we set
                Color updatedAccentColor = workbook.GetThemeColor(ThemeColorType.Accent1);
                Console.WriteLine($"Updated Accent1 Theme Color: {updatedAccentColor}");

                if (updatedAccentColor.ToArgb() != newAccentColor.ToArgb())
                {
                    throw new InvalidOperationException("The theme color for Accent1 was not updated correctly.");
                }

                // 6. Verify that the cell still references Accent1 (the ThemeColor object)
                Style retrievedStyle = targetCell.GetStyle();
                ThemeColor cellThemeColor = retrievedStyle.ForegroundThemeColor;

                if (cellThemeColor == null)
                {
                    throw new InvalidOperationException("Cell does not have a foreground theme color.");
                }

                if (cellThemeColor.ColorType != ThemeColorType.Accent1)
                {
                    throw new InvalidOperationException($"Cell foreground theme color type is {cellThemeColor.ColorType}, expected Accent1.");
                }

                Console.WriteLine("Cell correctly references Accent1 theme color.");

                // 7. Save the workbook to verify the visual result (optional)
                string outputPath = "ThemeAccentValidation.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'. Validation completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Validation failed: {ex.Message}");
                Environment.Exit(1);
            }
        }
    }
}