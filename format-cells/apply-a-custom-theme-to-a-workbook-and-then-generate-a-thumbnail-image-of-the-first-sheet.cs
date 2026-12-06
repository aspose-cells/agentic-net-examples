// Title: Apply a custom theme to an Excel workbook and create a PNG thumbnail of the first worksheet using Aspose.Cells for .NET
// Common Searches: how to set custom theme colors in an Aspose.Cells workbook with C# | generate a PNG thumbnail of the first sheet in an Excel file using Aspose.Cells .NET | Aspose.Cells C# render worksheet to image with ImageOrPrintOptions | apply default font and accent colors to an Excel workbook programmatically with Aspose.Cells | save workbook as XLSX after applying a custom theme using Aspose.Cells
// Tags: SetThemeColor Aspose.Cells C# | custom theme colors workbook | default font style Aspose.Cells | ImageOrPrintOptions PNG output | SheetRender worksheet thumbnail

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a new Workbook, fills it with sample data, applies custom accent colors and a default Arial font via SetThemeColor and DefaultStyle, saves the themed workbook as XLSX, configures ImageOrPrintOptions for PNG rendering, and uses SheetRender to generate a PNG thumbnail of the first worksheet.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and populate it with sample data
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            for (int row = 0; row < 20; row++)
            {
                cells[row, 0].PutValue($"Item {row + 1}");
                cells[row, 1].PutValue(row * 10);
            }

            // -----------------------------------------------------------------
            // 2. Apply a custom theme to the workbook
            // -----------------------------------------------------------------
            // Set custom accent colors
            workbook.SetThemeColor(ThemeColorType.Accent1, Color.FromArgb(255, 102, 102)); // Light Red
            workbook.SetThemeColor(ThemeColorType.Accent2, Color.FromArgb(102, 255, 102)); // Light Green
            workbook.SetThemeColor(ThemeColorType.Accent3, Color.FromArgb(102, 102, 255)); // Light Blue

            // Optionally set default font (Aspose.Cells does not expose a direct font scheme)
            Style defaultStyle = workbook.CreateStyle();
            defaultStyle.Font.Name = "Arial";
            workbook.DefaultStyle = defaultStyle;

            // Save the workbook to verify the theme (optional)
            string workbookPath = "ThemedWorkbook.xlsx";
            workbook.Save(workbookPath, SaveFormat.Xlsx);

            // -----------------------------------------------------------------
            // 3. Generate a thumbnail image of the first worksheet
            // -----------------------------------------------------------------
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                OnePagePerSheet = true,
                AllColumnsInOnePagePerSheet = true,
                HorizontalResolution = 150,
                VerticalResolution = 150
            };

            // Render the first (and only) page to a PNG file
            SheetRender sheetRender = new SheetRender(sheet, imgOptions);
            string thumbnailPath = "SheetThumbnail.png";
            sheetRender.ToImage(0, thumbnailPath);

            Console.WriteLine("Custom theme applied and thumbnail image generated successfully.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
