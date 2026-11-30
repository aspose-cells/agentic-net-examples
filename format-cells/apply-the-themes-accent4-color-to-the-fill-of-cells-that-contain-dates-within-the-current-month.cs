// Title: Apply the workbook’s Accent4 theme color as a solid fill to cells that contain dates from the current month using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells highlight cells that contain dates from this month with the workbook’s Accent4 theme color | Aspose.Cells .NET apply solid fill using ThemeColorType.Accent4 to datetime cells in the current month | How to set background color of date cells to the Accent4 theme color in an Excel file with Aspose.Cells | Iterate over used range in Aspose.Cells and style cells whose dates match the current month | Retrieve theme accent color and apply it conditionally to cells based on date values using Aspose.Cells C#
// Tags: accent4 theme fill Aspose.Cells | datetime cells current month styling C# | retrieve workbook theme color Aspose.Cells | conditional formatting based on date Aspose.Cells | solid background style Aspose.Cells .NET

using System;
using System.Drawing;
using Aspose.Cells;

namespace ApplyAccent4ToCurrentMonthDates
{
    // The example creates or loads a workbook, inserts sample dates, obtains the workbook's Accent4 theme color via GetThemeColor, builds a solid fill style with that color, scans all used cells, and applies the style to any cell whose value is a DateTime falling within the current month and year, then saves the workbook as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook (or load an existing one)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // For demonstration, populate the first worksheet with sample dates
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Sample dates: some in the current month, some outside
                DateTime now = DateTime.Now;
                cells["A1"].PutValue(now.AddDays(-5));   // current month
                cells["A2"].PutValue(now.AddDays(2));    // current month
                cells["A3"].PutValue(now.AddMonths(-1)); // previous month
                cells["A4"].PutValue(now.AddMonths(1));  // next month
                cells["A5"].PutValue("Not a date");      // text

                // -----------------------------------------------------------------
                // 2. Retrieve the theme's Accent4 color
                // -----------------------------------------------------------------
                // Use Workbook.GetThemeColor to obtain the Accent4 color.
                Color accent4Color = workbook.GetThemeColor(ThemeColorType.Accent4);

                // -----------------------------------------------------------------
                // 3. Create a style that uses the Accent4 color as a solid fill
                // -----------------------------------------------------------------
                Style accentStyle = workbook.CreateStyle();
                accentStyle.ForegroundColor = accent4Color;
                accentStyle.Pattern = BackgroundType.Solid;

                // -----------------------------------------------------------------
                // 4. Scan all used cells and apply the style to dates in the current month
                // -----------------------------------------------------------------
                int maxRow = cells.MaxDataRow;
                int maxCol = cells.MaxDataColumn;

                int currentYear = now.Year;
                int currentMonth = now.Month;

                for (int row = 0; row <= maxRow; row++)
                {
                    for (int col = 0; col <= maxCol; col++)
                    {
                        Cell cell = cells[row, col];

                        // Check if the cell contains a DateTime value
                        if (cell.Type == CellValueType.IsDateTime)
                        {
                            DateTime cellDate = cell.DateTimeValue;

                            // Verify the date is within the current month and year
                            if (cellDate.Year == currentYear && cellDate.Month == currentMonth)
                            {
                                // Apply the Accent4 fill style
                                cell.SetStyle(accentStyle);
                            }
                        }
                    }
                }

                // -----------------------------------------------------------------
                // 5. Save the modified workbook
                // -----------------------------------------------------------------
                string outputPath = "output.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
