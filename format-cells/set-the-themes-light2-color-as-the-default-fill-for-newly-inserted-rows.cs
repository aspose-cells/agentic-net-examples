// Title: How to set the default row fill to the Light2 theme color for newly inserted rows using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set default row background color to Light2 theme | C# Aspose.Cells apply Light2 theme as default fill for inserted rows | How to use ThemeColor Accent2 with tint to create Light2 row style in Aspose.Cells | Set workbook default style to Light2 theme color for new rows in Aspose.Cells .NET | Insert rows that automatically inherit Light2 theme fill using Aspose.Cells API
// Tags: default row style with ThemeColor in Aspose.Cells | Light2 theme color fill for rows .NET | Aspose.Cells workbook default style Accent2 tint | solid background using ThemeColor Accent2 C# | insert rows inherit default workbook style Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing; // For ThemeColor

namespace SetThemeLight2AsDefaultRowFill
{
    // The example creates a new workbook, builds a style that uses the Accent2 theme color with a positive tint to approximate the Light2 shade, assigns this style to the workbook's DefaultStyle, inserts rows to demonstrate that they inherit the Light2 fill, and saves the file as ThemeLight2DefaultRowFill.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "ThemeLight2DefaultRowFill.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // ------------------------------------------------------------
                // 1. Build a style that uses a light version of Accent2 (Light2) as a solid fill background
                // ------------------------------------------------------------
                Style rowStyle = workbook.CreateStyle();
                // Use ThemeColor with a positive tint to obtain a lighter shade (approximate Light2)
                rowStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent2, 0.5);
                rowStyle.Pattern = BackgroundType.Solid; // Solid fill

                // ------------------------------------------------------------
                // 2. Assign the style as the default style for the workbook.
                //    All newly inserted rows (and cells) will inherit this style.
                // ------------------------------------------------------------
                workbook.DefaultStyle = rowStyle;

                // ------------------------------------------------------------
                // 3. Demonstrate the effect by inserting a few rows
                // ------------------------------------------------------------
                sheet.Cells["A1"].PutValue("Header");
                sheet.Cells["A2"].PutValue("Row 1");
                sheet.Cells["A3"].PutValue("Row 2");

                // Insert a new row at index 2 (between Row 1 and Row 2)
                sheet.Cells.InsertRows(2, 1); // Inserts one row at row index 2 (zero‑based)

                // Insert another row at the bottom of the existing data
                int lastRow = sheet.Cells.MaxDataRow + 1;
                sheet.Cells.InsertRows(lastRow, 1);

                // Ensure the output directory exists
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Inserted rows should display the Light2 theme color as their background fill.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
