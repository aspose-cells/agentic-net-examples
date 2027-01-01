// Title: Replace the workbook theme Accent4 with a corporate green and verify chart series color using Aspose.Cells for .NET
// Common Searches: Aspose.Cells change workbook theme Accent4 to custom green in C# | C# code to modify Excel theme palette index 9 with Aspose.Cells | Verify that a chart series reflects a changed theme color using Aspose.Cells | How to use ChangePalette to update theme accent colors in Aspose.Cells .NET | Update Excel theme accent color and check chart color programmatically with Aspose.Cells
// Tags: Aspose.Cells ChangePalette accent color | update workbook theme palette index C# | chart series foreground color verification Aspose.Cells | apply corporate brand color to Excel theme Aspose.Cells | replace Accent4 palette entry Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

// The example loads an existing workbook (or creates a new one), adds sample data and a column chart, changes the workbook's theme Accent4 palette entry (index 9) to a corporate green using the ChangePalette method, retrieves the first chart series' foreground color to confirm it matches the new green, and saves the modified workbook.
class Program
{
    // Path to the input workbook (must exist). Adjust as needed.
    private const string InputPath = "input.xlsx";
    // Path where the modified workbook will be saved.
    private const string OutputPath = "output.xlsx";

    // Corporate green color (you can change the RGB values to match your brand).
    private static readonly Color CorporateGreen = Color.FromArgb(0, 128, 0); // #008000

    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Load the workbook (or create a new one if the file does not exist)
            // -----------------------------------------------------------------
            Workbook workbook;
            if (File.Exists(InputPath))
            {
                workbook = new Workbook(InputPath);
                Console.WriteLine($"Loaded workbook from \"{InputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Input file not found – a new workbook has been created.");
            }

            // -----------------------------------------------------------------
            // 2. Prepare sample data (required for a chart)
            // -----------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Value");
            cells["A2"].PutValue("Q1");
            cells["A3"].PutValue("Q2");
            cells["A4"].PutValue("Q3");
            cells["B2"].PutValue(10);
            cells["B3"].PutValue(20);
            cells["B4"].PutValue(30);

            // -----------------------------------------------------------------
            // 3. Add a column chart that uses the default theme colors
            // -----------------------------------------------------------------
            int chartIndex = sheet.Charts.Add(ChartType.Column, 6, 0, 20, 8);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("B2:B4", true);
            chart.NSeries.CategoryData = "A2:A4";

            // -----------------------------------------------------------------
            // 4. Replace the workbook theme's Accent4 with the corporate green.
            //    Aspose.Cells does not expose a direct setter for a theme accent,
            //    but the underlying palette entry can be changed. In the standard
            //    56‑color palette, the index for Accent4 is 9 (zero‑based).
            // -----------------------------------------------------------------
            const int Accent4PaletteIndex = 9; // Standard index for Accent4
            workbook.ChangePalette(CorporateGreen, Accent4PaletteIndex);
            Console.WriteLine($"Palette index {Accent4PaletteIndex} (Accent4) changed to corporate green {CorporateGreen}.");

            // -----------------------------------------------------------------
            // 5. Verify that the chart series now uses the new green color.
            //    The series area foreground color reflects the theme accent after
            //    the palette change.
            // -----------------------------------------------------------------
            // Retrieve the foreground color of the first series area.
            Color seriesColor = chart.NSeries[0].Area.ForegroundColor;

            bool isGreen = seriesColor.ToArgb() == CorporateGreen.ToArgb();
            Console.WriteLine($"Chart series foreground color: {seriesColor}");
            Console.WriteLine(isGreen
                ? "Verification succeeded: the chart series uses the corporate green."
                : "Verification failed: the chart series does NOT use the corporate green.");

            // -----------------------------------------------------------------
            // 6. Save the modified workbook.
            // -----------------------------------------------------------------
            workbook.Save(OutputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Modified workbook saved to \"{OutputPath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
