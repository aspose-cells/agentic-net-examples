// Title: Apply a grayscale custom theme to an Excel workbook and verify cell styles with Aspose.Cells for .NET
// Common Searches: C# example for creating a 12‑color grayscale theme using Aspose.Cells | how to style header row with Text1 theme color in Aspose.Cells | apply Accent1 and Accent2 background colors to rows via theme in Aspose.Cells | read back ThemeColor information of a cell after applying a custom theme in Aspose.Cells | save an Excel file with a custom theme applied using Aspose.Cells for .NET
// Tags: theme definition and application Aspose.Cells | header font theme color styling C# | accent background cell formatting Aspose.Cells | cell ThemeColor retrieval Aspose.Cells | save workbook with applied theme Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

// Demonstrates defining a 12‑color grayscale custom theme, applying it to a workbook, using theme‑based font and background colors for headers and data rows, reading back ThemeColor details for verification, and saving the result as GrayscaleThemeDemo.xlsx.
class Program
{
    static void Main()
    {
        // Initialize a new workbook
        Workbook workbook = new Workbook();
        Worksheet sheet = workbook.Worksheets[0];
        Cells cells = sheet.Cells;

        // --------------------------------------------------------------------
        // 1. Define a grayscale custom theme (12 colors required)
        // --------------------------------------------------------------------
        // Index mapping (as per Aspose.Cells documentation):
        // 0 - Background1, 1 - Text1, 2 - Background2, 3 - Text2,
        // 4-9 - Accent1..Accent6, 10 - Hyperlink, 11 - Followed Hyperlink
        Color[] grayTheme = new Color[]
        {
            Color.FromArgb(255, 255, 255), // Background1 (white)
            Color.FromArgb(0,   0,   0),   // Text1 (black)
            Color.FromArgb(240, 240, 240), // Background2 (light gray)
            Color.FromArgb(80,  80,  80),  // Text2 (dark gray)
            Color.FromArgb(200, 200, 200), // Accent1
            Color.FromArgb(170, 170, 170), // Accent2
            Color.FromArgb(140, 140, 140), // Accent3
            Color.FromArgb(110, 110, 110), // Accent4
            Color.FromArgb(80,  80,  80),  // Accent5
            Color.FromArgb(50,  50,  50),  // Accent6
            Color.FromArgb(0,   0, 255),   // Hyperlink (standard blue)
            Color.FromArgb(128, 0, 128)    // Followed Hyperlink (purple)
        };

        try
        {
            workbook.CustomTheme("GrayScaleTheme", grayTheme);
            Console.WriteLine("Custom grayscale theme applied successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Failed to apply custom theme: " + ex.Message);
            return;
        }

        // --------------------------------------------------------------------
        // 2. Populate sample data and apply theme‑based styles
        // --------------------------------------------------------------------
        // Header row
        cells["A1"].PutValue("Item");
        cells["B1"].PutValue("Price");
        cells["C1"].PutValue("Category");

        // Sample rows
        cells["A2"].PutValue("Apple");
        cells["B2"].PutValue(1.20);
        cells["C2"].PutValue("Fruit");

        cells["A3"].PutValue("Carrot");
        cells["B3"].PutValue(0.80);
        cells["C3"].PutValue("Vegetable");

        // Apply theme‑based font color (Text1) to header
        Style headerStyle = workbook.CreateStyle();
        headerStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Text1, 0);
        headerStyle.Font.IsBold = true;
        headerStyle.Pattern = BackgroundType.Solid;
        headerStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Background2, 0);
        for (int col = 0; col < 3; col++)
        {
            cells[0, col].SetStyle(headerStyle);
        }

        // Apply Accent1 background to first data row
        Style accentStyle1 = workbook.CreateStyle();
        accentStyle1.Pattern = BackgroundType.Solid;
        accentStyle1.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
        cells["A2"].SetStyle(accentStyle1);
        cells["B2"].SetStyle(accentStyle1);
        cells["C2"].SetStyle(accentStyle1);

        // Apply Accent2 background to second data row
        Style accentStyle2 = workbook.CreateStyle();
        accentStyle2.Pattern = BackgroundType.Solid;
        accentStyle2.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0);
        cells["A3"].SetStyle(accentStyle2);
        cells["B3"].SetStyle(accentStyle2);
        cells["C3"].SetStyle(accentStyle2);

        // --------------------------------------------------------------------
        // 3. Verification – read back style information and output to console
        // --------------------------------------------------------------------
        Console.WriteLine("\nVerification of cell styles:");
        VerifyCellStyle(cells["A1"], "A1 (Header)");
        VerifyCellStyle(cells["A2"], "A2 (Row 1)");
        VerifyCellStyle(cells["A3"], "A3 (Row 2)");

        // --------------------------------------------------------------------
        // 4. Save the workbook
        // --------------------------------------------------------------------
        string outPath = "GrayscaleThemeDemo.xlsx";
        try
        {
            workbook.Save(outPath, SaveFormat.Xlsx);
            Console.WriteLine($"\nWorkbook saved to '{outPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("Error saving workbook: " + ex.Message);
        }
    }

    static void VerifyCellStyle(Cell cell, string label)
    {
        Style style = cell.GetStyle();

        // Font theme color
        ThemeColor fontTheme = style.Font.ThemeColor;
        string fontInfo = fontTheme != null
            ? $"Font Theme: {fontTheme.ColorType}, Tint={fontTheme.Tint}"
            : "Font Theme: None";

        // Background (foreground) theme color
        ThemeColor bgTheme = style.ForegroundThemeColor;
        string bgInfo = bgTheme != null
            ? $"Background Theme: {bgTheme.ColorType}, Tint={bgTheme.Tint}"
            : "Background Theme: None";

        Console.WriteLine($"{label} -> {fontInfo}; {bgInfo}");
    }
}
