using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate arguments
        string inputPath = null;
        string outputPath = "output.xlsx";

        if (args.Length >= 1)
        {
            inputPath = args[0];
        }

        if (args.Length >= 2)
        {
            outputPath = args[1];
        }

        Workbook workbook = null;

        try
        {
            // Load existing workbook or create a new one with sample data
            if (!string.IsNullOrEmpty(inputPath))
            {
                workbook = new Workbook(inputPath);
                Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];
                // Sample data to illustrate header row
                ws.Cells["A1"].PutValue("Header1");
                ws.Cells["B1"].PutValue("Header2");
                ws.Cells["C1"].PutValue("Header3");
                ws.Cells["A2"].PutValue("Data A2");
                ws.Cells["B2"].PutValue("Data B2");
                ws.Cells["C2"].PutValue("Data C2");
                Console.WriteLine("Created a new workbook with sample data.");
            }

            // -----------------------------------------------------------------
            // 1. Define a custom theme where Accent2 (index 5) is a specific color.
            // -----------------------------------------------------------------
            Color[] customColors = new Color[12];
            // Fill with default colors first (optional). Here we just set Accent2.
            // Index mapping:
            // 0 Background1, 1 Text1, 2 Background2, 3 Text2,
            // 4 Accent1, 5 Accent2, 6 Accent3, 7 Accent4,
            // 8 Accent5, 9 Accent6, 10 Hyperlink, 11 Followed Hyperlink
            customColors[5] = Color.FromArgb(255, 102, 0); // A custom orange for Accent2

            // The rest can stay as empty (transparent) – Aspose will keep existing defaults.
            // Apply the custom theme
            workbook.CustomTheme("MyCustomTheme", customColors);
            Console.WriteLine("Applied custom theme with custom Accent2 color.");

            // -----------------------------------------------------------------
            // 2. Create a style that uses the Accent2 theme color for the font.
            // -----------------------------------------------------------------
            Style headerStyle = workbook.CreateStyle();
            // Use Accent2 theme color with no tint adjustment (0.0)
            headerStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent2, 0.0);
            headerStyle.Font.IsBold = true;
            // Ensure the style is applied as a solid fill (optional, not required for font color)
            headerStyle.Pattern = BackgroundType.Solid;

            // -----------------------------------------------------------------
            // 3. Apply the style to the header row (first row) of every worksheet.
            // -----------------------------------------------------------------
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                Cells cells = sheet.Cells;
                int maxColumn = cells.MaxColumn; // zero‑based index of the last used column
                for (int col = 0; col <= maxColumn; col++)
                {
                    Cell headerCell = cells[0, col]; // Row 0 = first row
                    headerCell.SetStyle(headerStyle);
                }
                Console.WriteLine($"Header style applied to worksheet \"{sheet.Name}\".");
            }

            // -----------------------------------------------------------------
            // 4. Save the workbook.
            // -----------------------------------------------------------------
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred: " + ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}