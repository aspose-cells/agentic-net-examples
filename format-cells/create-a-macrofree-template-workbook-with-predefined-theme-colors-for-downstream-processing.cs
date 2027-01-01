// Title: Create a macro‑free Excel template workbook with a custom color theme and theme‑based cell styles using Aspose.Cells for .NET (C#)
// Common Searches: how to define a custom 12‑color theme in Aspose.Cells C# | generate a macro‑free Excel template workbook and apply theme colors to cells using Aspose.Cells | set the default font theme color for an Aspose.Cells workbook in C# | apply Accent1 and Accent2 theme colors to header cells with Aspose.Cells | save a macro‑free workbook as .xlsx after creating a custom theme in .NET
// Tags: custom theme creation Aspose.Cells C# | theme‑based cell styling Aspose.Cells | macro‑free workbook generation Aspose.Cells | apply accent colors to Excel cells Aspose.Cells | set default workbook style theme Aspose.Cells | save workbook as xlsx Aspose.Cells | define 12‑color Excel theme Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace TemplateWorkbookCreator
{
    // The example creates a new macro‑free Workbook, defines a 12‑color custom theme with Aspose.Cells' CustomTheme method, and applies theme‑based styles to header, sub‑header, and data rows using ThemeColor types (Accent1‑Accent6, Text2, etc.). It also sets the workbook's default font to an accent color and saves the result as a macro‑free TemplateWorkbook.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook (macro‑free by default)
                Workbook workbook = new Workbook();

                // Define 12 custom theme colors (order must match Aspose.Cells specification)
                // 0: Background1, 1: Text1, 2: Background2, 3: Text2,
                // 4: Accent1, 5: Accent2, 6: Accent3, 7: Accent4,
                // 8: Accent5, 9: Accent6, 10: Hyperlink, 11: Followed Hyperlink
                Color[] customColors = new Color[]
                {
                    Color.FromArgb(255, 255, 255), // Background1 – white
                    Color.FromArgb(0, 0, 0),       // Text1 – black
                    Color.FromArgb(242, 242, 242), // Background2 – light gray
                    Color.FromArgb(80, 80, 80),    // Text2 – dark gray
                    Color.FromArgb(0, 112, 192),   // Accent1 – blue
                    Color.FromArgb(255, 192, 0),   // Accent2 – orange
                    Color.FromArgb(112, 173, 71),  // Accent3 – green
                    Color.FromArgb(255, 0, 0),     // Accent4 – red
                    Color.FromArgb(112, 48, 160),  // Accent5 – purple
                    Color.FromArgb(0, 176, 80),    // Accent6 – teal
                    Color.FromArgb(0, 0, 255),     // Hyperlink – blue
                    Color.FromArgb(128, 0, 128)    // Followed Hyperlink – purple
                };

                // Apply the custom theme to the workbook
                workbook.CustomTheme("MyCustomTheme", customColors);

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Create a header cell using ThemeColor for Font (Accent1) and Background (Accent2)
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.0);
                headerStyle.Font.Size = 14;
                headerStyle.Font.IsBold = true;
                headerStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0.0);
                headerStyle.Pattern = BackgroundType.Solid;
                cells["A1"].PutValue("Template Header");
                cells["A1"].SetStyle(headerStyle);

                // Create a sub‑header using BackgroundThemeColor (Accent3) and ForegroundThemeColor (Text2)
                Style subHeaderStyle = workbook.CreateStyle();
                subHeaderStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Text2, 0.0);
                subHeaderStyle.Font.Size = 12;
                subHeaderStyle.Font.IsBold = true;
                subHeaderStyle.BackgroundThemeColor = new ThemeColor(ThemeColorType.Accent3, 0.0);
                subHeaderStyle.Pattern = BackgroundType.Solid;
                cells["A2"].PutValue("Sub‑Header");
                cells["A2"].SetStyle(subHeaderStyle);

                // Populate a few sample rows with theme‑based styling
                for (int row = 3; row <= 5; row++)
                {
                    // Example data
                    cells[$"A{row}"].PutValue($"Item {row - 2}");
                    cells[$"B{row}"].PutValue((row - 2) * 10);

                    // Apply a style that uses Accent4 for foreground and Accent5 for background
                    Style dataStyle = workbook.CreateStyle();
                    dataStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent4, 0.0);
                    dataStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent5, 0.0);
                    dataStyle.Pattern = BackgroundType.Solid;
                    cells[$"A{row}"].SetStyle(dataStyle);
                    cells[$"B{row}"].SetStyle(dataStyle);
                }

                // Set the default style of the workbook to use Accent6 for fonts (demonstrates downstream effect)
                Style defaultStyle = workbook.DefaultStyle;
                defaultStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent6, 0.0);
                workbook.DefaultStyle = defaultStyle;

                // Save the template workbook (macro‑free)
                string outputPath = "TemplateWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Template workbook created successfully at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error creating template workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
