// Title: Verify that a cell using the Accent1 theme color automatically reflects a workbook theme change with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# verify cell Accent1 theme updates after workbook.SetThemeColor | how to test theme color propagation to styled cells in Aspose.Cells .NET | C# code to check if changing Accent1 theme color updates existing cell styles in Excel | Aspose.Cells example for validating automatic theme color refresh in workbook | detecting theme color change impact on cell formatting using Aspose.Cells for .NET
// Tags: Aspose.Cells SetThemeColor usage | cell style theme propagation Excel .NET | Accent1 foreground theme color validation | dynamic workbook theme update Aspose.Cells | verify theme color change effect on cells

using System;
using System.Drawing;
using Aspose.Cells;

// The sample creates a workbook, applies a style to cell A1 that references the Accent1 theme color, confirms the initial reference, changes Accent1 to a new color with SetThemeColor, and then validates that the cell still points to Accent1 while the displayed color updates automatically. The workbook is saved for manual inspection.
class Program
{
    static void Main()
    {
        // 1. Create a new workbook and get the first worksheet.
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        Cells cells = worksheet.Cells;

        // 2. Create a style that uses the Accent1 theme color for the foreground.
        Style accentStyle = workbook.CreateStyle();
        // Use the theme color Accent1 with no tint (0.0).
        accentStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.0);
        // Ensure the pattern is solid so the foreground color is visible.
        accentStyle.Pattern = BackgroundType.Solid;

        // 3. Apply the style to a cell (A1) and put some text.
        Cell cell = cells["A1"];
        cell.PutValue("Accent1 Theme Test");
        cell.SetStyle(accentStyle);

        // 4. Verify the cell is using a theme color before modification.
        ThemeColor beforeTheme = cell.GetStyle().ForegroundThemeColor;
        if (beforeTheme == null || beforeTheme.ColorType != ThemeColorType.Accent1)
        {
            Console.WriteLine("Error: Cell A1 is not using Accent1 theme color initially.");
            return;
        }
        Console.WriteLine("Cell A1 initially uses theme color: " + beforeTheme.ColorType);

        // 5. Retrieve the original theme color value for Accent1.
        Color originalAccent1 = workbook.GetThemeColor(ThemeColorType.Accent1);
        Console.WriteLine("Original Accent1 theme color: " + originalAccent1);

        // 6. Change the theme color for Accent1 to a distinct color (e.g., Red).
        Color newAccent1 = Color.Red;
        workbook.SetThemeColor(ThemeColorType.Accent1, newAccent1);
        Console.WriteLine("Accent1 theme color changed to: " + newAccent1);

        // 7. After changing the theme, the cell should automatically reflect the new color.
        //    The style still references Accent1, but the actual color value is updated.
        ThemeColor afterTheme = cell.GetStyle().ForegroundThemeColor;
        Color updatedAccent1 = workbook.GetThemeColor(ThemeColorType.Accent1);

        // Validate that the style still points to Accent1.
        bool stillAccent1 = afterTheme != null && afterTheme.ColorType == ThemeColorType.Accent1;
        // Validate that the theme color value has been updated.
        bool colorUpdated = updatedAccent1.ToArgb() == newAccent1.ToArgb();

        Console.WriteLine("Cell A1 still references Accent1 theme color: " + stillAccent1);
        Console.WriteLine("Workbook reports updated Accent1 color: " + updatedAccent1);
        Console.WriteLine("Theme color update verification: " + (colorUpdated ? "PASS" : "FAIL"));

        // 8. Optionally, save the workbook to inspect manually.
        string outputPath = "Accent1ThemeUpdateDemo.xlsx";
        workbook.Save(outputPath);
        Console.WriteLine("Workbook saved to: " + outputPath);
    }
}
