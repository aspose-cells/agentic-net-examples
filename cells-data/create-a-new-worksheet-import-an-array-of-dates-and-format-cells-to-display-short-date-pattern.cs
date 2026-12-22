using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add a new worksheet named "Dates"
            int sheetIndex = workbook.Worksheets.Add();
            Worksheet sheet = workbook.Worksheets[sheetIndex];
            sheet.Name = "Dates";

            // Prepare an array of dates
            DateTime[] dates = new DateTime[]
            {
                new DateTime(2023, 1, 1),
                new DateTime(2023, 2, 14),
                new DateTime(2023, 3, 15),
                new DateTime(2023, 4, 1)
            };

            // Insert dates into the worksheet starting at cell A1
            for (int i = 0; i < dates.Length; i++)
            {
                // Put the DateTime value into the cell
                sheet.Cells[i, 0].PutValue(dates[i]);
            }

            // Create a style with short date number format (ID 14)
            Style shortDateStyle = workbook.CreateStyle();
            shortDateStyle.Number = 14; // Short date pattern (e.g., mm/dd/yyyy)

            // Apply the style to each date cell
            for (int i = 0; i < dates.Length; i++)
            {
                Cell cell = sheet.Cells[i, 0];
                cell.SetStyle(shortDateStyle);
            }

            // Define output file path
            string outputPath = "Dates.xlsx";

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}