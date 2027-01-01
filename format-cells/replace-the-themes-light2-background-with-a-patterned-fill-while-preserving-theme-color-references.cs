// Title: How to set a diagonal stripe patterned fill using the workbook’s Theme Background2 color in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set diagonal stripe pattern with ThemeColor Background2 | preserve Excel theme colors when applying a patterned fill using Aspose.Cells | apply a default style with diagonal stripe fill to all cells in a workbook Aspose.Cells | use ThemeColor Background2 for both foreground and background in an Aspose.Cells style | create a patterned background fill for an Excel file with Aspose.Cells .NET
// Tags: diagonal stripe patterned fill Aspose.Cells | theme background2 color Aspose.Cells | default workbook style Aspose.Cells .NET | apply style to cell range Aspose.Cells | preserve theme color reference Excel Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new Workbook, defines a Style that uses the theme's Background2 color for both foreground and background, applies a diagonal stripe pattern, sets this style as the workbook's default style, writes sample data to cells A1‑A3, explicitly applies the style to the range, and saves the file as Background2PatternedFill.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();

            // -----------------------------------------------------------------
            // 2. Create a style that uses the theme's Background2 color for both
            //    foreground and background, and apply a diagonal pattern.
            // -----------------------------------------------------------------
            Style patternedStyle = workbook.CreateStyle();

            // Set a diagonal pattern for the fill (LightDown equivalent).
            patternedStyle.Pattern = BackgroundType.DiagonalStripe;

            // Preserve the theme reference by using ThemeColor with Background2.
            // Tint of 0 means no change to the original theme color.
            ThemeColor themeColor = new ThemeColor(ThemeColorType.Background2, 0);

            patternedStyle.ForegroundThemeColor = themeColor;
            patternedStyle.BackgroundThemeColor = themeColor;

            // Apply the style as the default style so that all cells inherit it.
            workbook.DefaultStyle = patternedStyle;

            // -----------------------------------------------------------------
            // 3. Demonstrate that the style is applied.
            // -----------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            cells["A1"].PutValue("Patterned Background2 Fill");
            cells["A2"].PutValue("Cell 2");
            cells["A3"].PutValue("Cell 3");

            // Apply the style explicitly to a range to show that it works.
            StyleFlag flag = new StyleFlag { All = true };
            cells.CreateRange("A1:A3").ApplyStyle(patternedStyle, flag);

            // -----------------------------------------------------------------
            // 4. Save the workbook.
            // -----------------------------------------------------------------
            string outputPath = "Background2PatternedFill.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
