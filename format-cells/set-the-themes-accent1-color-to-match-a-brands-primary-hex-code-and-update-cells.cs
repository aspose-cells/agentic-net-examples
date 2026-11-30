// Title: How to set the Accent1 theme color to a brand hex value and style a cell range with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set theme Accent1 color using hex code | Apply a custom theme color to a range of cells in Excel with Aspose.Cells .NET | Create a style that uses the workbook's Accent1 theme color in C# | Change Excel theme colors programmatically with Aspose.Cells | Save workbook after updating theme colors in Aspose.Cells C#
// Tags: set theme accent1 color Aspose.Cells .NET | create style with theme color Aspose.Cells | apply style to cell range Aspose.Cells | update workbook theme colors programmatically | excel theme color customization Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ThemeAccentUpdater
{
    // The example loads or creates an Excel workbook, sets the workbook's Accent1 theme color to a specified brand hex code, builds a style that uses this theme color for both font and background, applies the style to the range B2:C5, and saves the updated workbook.
    class Program
    {
        static void Main(string[] args)
        {
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            try
            {
                Workbook workbook;

                // Load existing workbook if present, otherwise create a new one
                if (File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine("Created a new workbook because the input file was not found.");
                }

                // ------------------------------------------------------------
                // 1. Set the theme's Accent1 color to the brand's primary hex code
                // ------------------------------------------------------------
                string brandHex = "#FF5733";
                Color brandColor = ColorTranslator.FromHtml(brandHex);

                // Set the Accent1 theme color using the Workbook API
                workbook.SetThemeColor(ThemeColorType.Accent1, brandColor);
                Console.WriteLine($"Theme Accent1 color set to {brandHex}.");

                // ------------------------------------------------------------
                // 2. Create a style that uses the updated Accent1 theme color
                // ------------------------------------------------------------
                Style accentStyle = workbook.CreateStyle();

                // Use the theme color for the font and cell background
                accentStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
                accentStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent1, 0);
                accentStyle.Pattern = BackgroundType.Solid;

                // ------------------------------------------------------------
                // 3. Apply the style to a range of cells
                // ------------------------------------------------------------
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data
                sheet.Cells["B2"].PutValue("Brand Header");
                sheet.Cells["B3"].PutValue("Item 1");
                sheet.Cells["C3"].PutValue(123);
                sheet.Cells["B4"].PutValue("Item 2");
                sheet.Cells["C4"].PutValue(456);
                sheet.Cells["B5"].PutValue("Item 3");
                sheet.Cells["C5"].PutValue(789);

                // Define the range to style
                Aspose.Cells.Range targetRange = sheet.Cells.CreateRange("B2:C5");

                // Apply the style to the entire range
                StyleFlag flag = new StyleFlag { All = true };
                targetRange.ApplyStyle(accentStyle, flag);
                Console.WriteLine("Applied Accent1 style to range B2:C5.");

                // ------------------------------------------------------------
                // 4. Save the workbook
                // ------------------------------------------------------------
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
