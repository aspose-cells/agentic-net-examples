// Title: Apply the Light1 theme background to every other row in an Excel worksheet using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells apply Light1 theme color to odd rows in Excel | set alternating row shading with theme background using Aspose.Cells .NET | how to use StyleFlag to color every second row with Background1 in Aspose.Cells | apply solid background from workbook theme to alternate rows in C# | Aspose.Cells create style with BackgroundThemeColor and apply to rows
// Tags: alternating row background Aspose.Cells | BackgroundThemeColor style C# | StyleFlag cell shading Aspose.Cells | theme based row shading Excel .NET | create style with Background1 color Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads an existing XLSX file, creates a solid style that uses the workbook's Light1 (Background1) theme color, and applies this style only to the background of every odd‑indexed row (rows 2, 4, 6, …) using a StyleFlag that enables cell shading. The modified workbook is then saved as a new XLSX file.
class Program
{
    static void Main(string[] args)
    {
        // Input and output file paths (adjust as needed)
        string inputPath = "input.xlsx";
        string outputPath = "output.xlsx";

        // Ensure the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.Error.WriteLine($"Input file not found: {inputPath}");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            // Work with the first worksheet (or change index as required)
            Worksheet worksheet = workbook.Worksheets[0];

            // Determine the last row that contains data
            int lastRow = worksheet.Cells.MaxDataRow;

            // Create a style that uses the theme's Background1 color as background
            Style alternateStyle = workbook.CreateStyle();
            alternateStyle.Pattern = BackgroundType.Solid;
            // Apply the Background1 theme color as background
            alternateStyle.BackgroundThemeColor = new ThemeColor(ThemeColorType.Background1, 0);

            // Define which style attributes should be applied (only background shading)
            StyleFlag styleFlag = new StyleFlag
            {
                CellShading = true,   // Apply background color
                Font = false,
                FontColor = false,
                Borders = false,
                HorizontalAlignment = false,
                VerticalAlignment = false,
                WrapText = false,
                ShrinkToFit = false,
                Indent = false,
                Locked = false
            };

            // Apply the style to every alternate row (rows 2,4,6,... – zero‑based index 1,3,5,...)
            for (int rowIndex = 0; rowIndex <= lastRow; rowIndex++)
            {
                if (rowIndex % 2 == 1) // odd index => second, fourth, etc.
                {
                    // Apply style to the entire row
                    worksheet.Cells.Rows[rowIndex].ApplyStyle(alternateStyle, styleFlag);
                }
            }

            // Save the modified workbook
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine("Successfully applied Background1 background to alternate rows.");
            Console.WriteLine($"Output saved to: {outputPath}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred while processing the workbook:");
            Console.Error.WriteLine(ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
