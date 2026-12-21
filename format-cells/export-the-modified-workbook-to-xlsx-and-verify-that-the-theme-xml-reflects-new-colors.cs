// Title: Save a workbook with a custom theme color to XLSX and confirm the color in the theme XML using Aspose.Cells for .NET
// Common Searches: how to set a custom theme accent color in Aspose.Cells and export to XLSX in C# | read xl/theme/theme1.xml from a generated XLSX to verify theme changes with Aspose.Cells | check if SetThemeColor updates the theme XML in an Aspose.Cells workbook | C# code to extract theme1.xml from an XLSX file saved by Aspose.Cells | verify hex color value in theme XML after saving workbook with Aspose.Cells
// Tags: SetThemeColor API Aspose.Cells | save workbook as xlsx with custom theme | extract theme1.xml from xlsx package | verify theme color hex in theme XML | custom theme accent color Aspose.Cells

using System;
using System.Drawing;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;

// The example creates a new Workbook, changes the Accent1 theme color to red using SetThemeColor, applies the style to a cell, saves the file as ModifiedTheme.xlsx, opens the XLSX as a zip archive, reads the xl/theme/theme1.xml part, and confirms that the hex string "FF0000" appears in the XML, proving the custom theme was persisted.
class Program
{
    static void Main()
    {
        // Define output file path
        string outputPath = Path.Combine(Directory.GetCurrentDirectory(), "ModifiedTheme.xlsx");

        try
        {
            // -------------------------------------------------
            // 1. Create a new workbook and modify its theme
            // -------------------------------------------------
            Workbook workbook = new Workbook();

            // Choose a theme color type to modify (e.g., Accent1)
            ThemeColorType themeType = ThemeColorType.Accent1;

            // Define the new color (pure red)
            Color newColor = Color.FromArgb(255, 0, 0); // #FF0000

            // Apply the new theme color to the workbook
            workbook.SetThemeColor(themeType, newColor);

            // (Optional) Apply the theme color to a cell to see the effect
            Worksheet sheet = workbook.Worksheets[0];
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("Theme Accent1 = Red");

            Style style = workbook.CreateStyle();
            style.Font.ThemeColor = new ThemeColor(themeType, 0); // no tint
            cell.SetStyle(style);

            // -------------------------------------------------
            // 2. Save the workbook as XLSX
            // -------------------------------------------------
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to: {outputPath}");

            // -------------------------------------------------
            // 3. Open the generated XLSX (ZIP package) and read theme XML
            // -------------------------------------------------
            string themeXmlContent;
            using (ZipArchive zip = ZipFile.OpenRead(outputPath))
            {
                // The theme part is stored at xl/theme/theme1.xml
                ZipArchiveEntry themeEntry = zip.GetEntry("xl/theme/theme1.xml");
                if (themeEntry == null)
                {
                    Console.WriteLine("Error: theme1.xml not found in the XLSX package.");
                    return;
                }

                using (Stream themeStream = themeEntry.Open())
                using (StreamReader reader = new StreamReader(themeStream))
                {
                    themeXmlContent = reader.ReadToEnd();
                }
            }

            // -------------------------------------------------
            // 4. Verify that the theme XML contains the new color
            // -------------------------------------------------
            // Theme colors are stored as hex strings without the leading '#', e.g., "FF0000"
            string expectedHex = newColor.R.ToString("X2") +
                                 newColor.G.ToString("X2") +
                                 newColor.B.ToString("X2");

            if (themeXmlContent.IndexOf(expectedHex, StringComparison.OrdinalIgnoreCase) >= 0)
            {
                Console.WriteLine($"Verification succeeded: theme XML contains the color #{expectedHex}.");
            }
            else
            {
                Console.WriteLine($"Verification failed: theme XML does NOT contain the color #{expectedHex}.");
                Console.WriteLine("Theme XML excerpt:");
                Console.WriteLine(themeXmlContent.Substring(0, Math.Min(500, themeXmlContent.Length)));
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An exception occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
