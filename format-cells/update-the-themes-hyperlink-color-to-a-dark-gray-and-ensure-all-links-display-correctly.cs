using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a new workbook and add a sample hyperlink
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook(); // new workbook with one worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Add a hyperlink to cell A1 (row 0, column 0)
            // Overload: Add(firstRow, firstColumn, totalRows, totalColumns, address)
            sheet.Hyperlinks.Add(0, 0, 1, 1, "https://www.example.com");

            // -----------------------------------------------------------------
            // 2. Update the theme's hyperlink colors to dark gray
            // -----------------------------------------------------------------
            // Dark gray color
            Color darkGray = Color.FromArgb(64, 64, 64);

            // Set hyperlink and followed‑hyperlink colors using theme color API
            workbook.SetThemeColor(ThemeColorType.Hyperlink, darkGray);
            workbook.SetThemeColor(ThemeColorType.FollowedHyperlink, darkGray);

            // -----------------------------------------------------------------
            // 3. Save the workbook
            // -----------------------------------------------------------------
            string outputPath = "UpdatedHyperlinkTheme.xlsx";

            // Ensure the directory for the output file exists (if any)
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            Console.WriteLine("The theme's hyperlink color has been set to dark gray.");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors – do not hide failures.
            Console.WriteLine("An error occurred while processing the workbook:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}