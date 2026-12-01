// Title: Generate a macro‑free Excel template with a custom color theme using Aspose.Cells for .NET
// Common Searches: how to generate a macro‑free Excel template with custom theme colors in C# using Aspose.Cells | Aspose.Cells C# set custom workbook theme and save as XLSX template | create Excel workbook template without macros and apply custom theme palette Aspose.Cells .NET | C# code to define and apply a custom theme palette in an Aspose.Cells workbook | save an Aspose.Cells workbook as a macro‑free template file
// Tags: custom workbook theme Aspose.Cells | Excel template without macros Aspose.Cells | apply custom theme colors C# | save workbook as XLSX template Aspose.Cells | ThemeColorType styling Aspose.Cells

using System;
using System.Drawing;
using Aspose.Cells;

namespace TemplateWorkbookGenerator
{
    // The example creates a new macro‑free Workbook, defines a 12‑color custom theme palette, applies it with CustomTheme, styles header, column titles, and sample data rows using ThemeColor types, and saves the result as an XLSX template file suitable for downstream processing.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (macro‑free by default)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Define 12 custom theme colors (Background1, Text1, Background2, Text2, Accent1‑Accent6, Hyperlink, Followed Hyperlink)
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
                    Color.FromArgb(255, 0, 255),   // Accent5 – magenta
                    Color.FromArgb(0, 176, 80),    // Accent6 – teal
                    Color.FromArgb(0, 0, 255),     // Hyperlink – blue
                    Color.FromArgb(128, 0, 128)    // Followed Hyperlink – purple
                };

                // Apply the custom theme to the workbook
                workbook.CustomTheme("MyTemplateTheme", customColors);

                // Header cell using Accent1
                Cell header = cells["A1"];
                header.PutValue("Sales Report – Template");
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent1, 0.0);
                headerStyle.Font.Size = 16;
                headerStyle.Font.IsBold = true;
                headerStyle.Pattern = BackgroundType.Solid;
                headerStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Background2, 0.0);
                header.SetStyle(headerStyle);

                // Column titles using Accent2
                string[] titles = { "Region", "Quarter", "Sales", "Growth%" };
                for (int i = 0; i < titles.Length; i++)
                {
                    Cell titleCell = cells[2, i];
                    titleCell.PutValue(titles[i]);
                    Style titleStyle = workbook.CreateStyle();
                    titleStyle.Font.ThemeColor = new ThemeColor(ThemeColorType.Accent2, 0.0);
                    titleStyle.Font.IsBold = true;
                    titleStyle.Pattern = BackgroundType.Solid;
                    titleStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Background1, 0.0);
                    titleCell.SetStyle(titleStyle);
                }

                // Sample data rows using Accent3‑Accent6 for foreground
                object[,] sampleData = new object[,]
                {
                    { "North", "Q1", 120000, 5.2 },
                    { "South", "Q1", 95000, 3.8 },
                    { "East",  "Q1", 110000, 4.5 },
                    { "West",  "Q1", 105000, 4.0 }
                };

                ThemeColorType[] dataColors = {
                    ThemeColorType.Accent3,
                    ThemeColorType.Accent4,
                    ThemeColorType.Accent5,
                    ThemeColorType.Accent6
                };

                for (int row = 0; row < sampleData.GetLength(0); row++)
                {
                    for (int col = 0; col < sampleData.GetLength(1); col++)
                    {
                        Cell dataCell = cells[3 + row, col];
                        dataCell.PutValue(sampleData[row, col]);

                        Style dataStyle = workbook.CreateStyle();
                        dataStyle.Font.ThemeColor = new ThemeColor(dataColors[row % dataColors.Length], 0.0);
                        dataCell.SetStyle(dataStyle);
                    }
                }

                // Save the workbook as a template (XLSX without macros)
                string outputPath = "TemplateWorkbook.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Template workbook created successfully at: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the template workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
