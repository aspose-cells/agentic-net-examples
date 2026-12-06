// Title: Apply the Theme Accent6 Color to the Header Row of an Excel Report with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set ThemeColor Accent6 for header row | how to style Excel header using theme accent colors in Aspose.Cells | apply solid background Accent6 theme to Excel header cells with Aspose.Cells | create bold header style with Accent6 theme color in C# Aspose.Cells | generate Excel report with themed header row using Aspose.Cells .NET
// Tags: theme accent6 header style Aspose.Cells | foreground theme color Accent6 C# | solid background theme color Accent6 Excel | bold header font with theme color Aspose.Cells | styled Excel report generation Aspose.Cells .NET

using System;
using Aspose.Cells;

namespace AsposeCellsThemeAccent6Demo
{
    // The example creates a new workbook, writes header titles to the first row, defines a style that uses the ThemeColor Accent6 for the foreground and a lighter Accent6 shade for the solid background, makes the font bold, applies this style to each header cell, fills sample data rows with formulas, auto‑fits columns, and saves the file as Report.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Define header titles
                string[] headers = { "Product", "Category", "Quantity", "Unit Price", "Total" };

                // Populate header row (row index 0)
                for (int col = 0; col < headers.Length; col++)
                {
                    cells[0, col].PutValue(headers[col]);
                }

                // Create a style that uses the theme's Accent6 color for the foreground (text) and a solid background
                Style headerStyle = workbook.CreateStyle();
                // Set the foreground (text) to Accent6 with no tint adjustment
                headerStyle.ForegroundThemeColor = new ThemeColor(ThemeColorType.Accent6, 0);
                // Optionally set a background theme color (e.g., a lighter shade of Accent6)
                headerStyle.BackgroundThemeColor = new ThemeColor(ThemeColorType.Accent6, 0.5);
                headerStyle.Pattern = BackgroundType.Solid;
                // Make the header bold
                headerStyle.Font.IsBold = true;

                // Apply the style to each cell in the header row
                for (int col = 0; col < headers.Length; col++)
                {
                    cells[0, col].SetStyle(headerStyle);
                }

                // Add some sample data rows starting from row index 1
                object[,] data = {
                    { "Apple", "Fruit", 120, 0.5 },
                    { "Banana", "Fruit", 85, 0.3 },
                    { "Carrot", "Vegetable", 60, 0.2 },
                    { "Detergent", "Household", 30, 3.5 }
                };

                for (int row = 0; row < data.GetLength(0); row++)
                {
                    for (int col = 0; col < data.GetLength(1); col++)
                    {
                        cells[row + 1, col].PutValue(data[row, col]);
                    }
                    // Calculate Total = Quantity * Unit Price
                    cells[row + 1, 4].Formula = $"=C{row + 2}*D{row + 2}";
                }

                // Auto-fit columns for better appearance
                sheet.AutoFitColumns();

                // Save the workbook to a file
                string outputPath = "Report.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Report generated successfully and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while generating the report:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
