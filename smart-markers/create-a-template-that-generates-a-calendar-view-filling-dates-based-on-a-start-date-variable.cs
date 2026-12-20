// Title: Generate a month‑view calendar worksheet in Excel using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells generate calendar worksheet from a start date | How to fill an Excel sheet with all dates of a month using Aspose.Cells | Set day name headers and style them in an Aspose.Cells calendar template | Apply built‑in date format and center alignment to cells in Aspose.Cells | Save generated calendar as .xlsx with Aspose.Cells in .NET
// Tags: Aspose.Cells generate calendar worksheet | C# populate Excel cells with sequential dates | style day‑name header row Aspose.Cells | apply built‑in date format to worksheet cells | save Aspose.Cells workbook as xlsx file

using System;
using Aspose.Cells;
using System.Drawing;

// The example defines a start date, creates a new Workbook, adds a worksheet named "Calendar", writes day‑of‑week headers with styling, calculates the first weekday, and fills the sheet with sequential date values for the entire month, applying a built‑in date format and center alignment. Column widths and row heights are adjusted for readability, and the workbook is saved as Calendar.xlsx.
class Program
{
    static void Main()
    {
        // Define the start date for the calendar (first day of the month)
        DateTime startDate = new DateTime(2023, 5, 1);

        // Create a new workbook and get the first worksheet
        Workbook workbook = new Workbook();
        Worksheet worksheet = workbook.Worksheets[0];
        worksheet.Name = "Calendar";

        // Day names for the header row (Sunday = 0)
        string[] dayNames = new string[]
        {
            "Sunday", "Monday", "Tuesday", "Wednesday", "Thursday", "Friday", "Saturday"
        };

        // Populate header row with day names and apply styling
        for (int c = 0; c < 7; c++)
        {
            Cell headerCell = worksheet.Cells[0, c];
            headerCell.PutValue(dayNames[c]);

            Style headerStyle = headerCell.GetStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.HorizontalAlignment = TextAlignmentType.Center;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            headerCell.SetStyle(headerStyle);

            // Set a reasonable column width
            worksheet.Cells.SetColumnWidth(c, 15);
        }

        // Determine the weekday of the first day (0 = Sunday)
        int firstWeekday = (int)startDate.DayOfWeek;
        int daysInMonth = DateTime.DaysInMonth(startDate.Year, startDate.Month);

        int row = 1;               // Start filling dates from row 1 (below header)
        int col = firstWeekday;    // Start column based on the first weekday

        // Fill the calendar with dates
        for (int day = 1; day <= daysInMonth; day++)
        {
            Cell dateCell = worksheet.Cells[row, col];
            DateTime currentDate = new DateTime(startDate.Year, startDate.Month, day);
            dateCell.PutValue(currentDate);

            // Apply date format and alignment
            Style dateStyle = dateCell.GetStyle();
            dateStyle.Number = 14; // Built‑in date format "m/d/yyyy"
            dateStyle.HorizontalAlignment = TextAlignmentType.Center;
            dateCell.SetStyle(dateStyle);

            // Move to the next cell
            col++;
            if (col > 6) // End of week, move to next row
            {
                col = 0;
                row++;
            }
        }

        // Adjust row heights for better readability
        for (int r = 0; r <= row; r++)
        {
            worksheet.Cells.SetRowHeight(r, 20);
        }

        // Save the workbook to a file
        string outputFile = "Calendar.xlsx";
        try
        {
            workbook.Save(outputFile);
            Console.WriteLine($"Calendar workbook successfully saved to \"{outputFile}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to save workbook: {ex.Message}");
        }
    }
}
