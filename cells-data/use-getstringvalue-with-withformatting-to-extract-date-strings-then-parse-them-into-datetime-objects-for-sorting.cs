using Aspose.Cells;
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;

class Program
{
    static void Main()
    {
        const string inputPath = "input.xlsx";
        const string outputPath = "output.xlsx";

        // Verify that the input file exists to avoid FileNotFoundException
        if (!File.Exists(inputPath))
        {
            Console.WriteLine($"Input file \"{inputPath}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputPath);
            Worksheet sheet = workbook.Worksheets[0];

            // Collect DateTime values extracted as formatted strings
            List<DateTime> dateList = new List<DateTime>();

            // Assume dates are in column A (index 0) starting at row 0
            int row = 0;
            int maxRow = sheet.Cells.MaxDataRow; // limit to the last used row

            while (row <= maxRow)
            {
                Cell cell = sheet.Cells[row, 0];

                // Determine if the cell is blank (no value)
                bool isBlank = cell.Type == CellValueType.IsNull || string.IsNullOrEmpty(cell.StringValue);
                if (isBlank)
                {
                    row++;
                    continue;
                }

                // Get the cell's displayed text (formatted)
                string formattedDate = cell.StringValue;

                if (!string.IsNullOrEmpty(formattedDate))
                {
                    // Try to parse the formatted string into a DateTime object
                    if (DateTime.TryParse(formattedDate, CultureInfo.CurrentCulture, DateTimeStyles.None, out DateTime dt))
                    {
                        dateList.Add(dt);
                    }
                    else
                    {
                        // Custom parsing logic can be added here if needed
                    }
                }

                row++;
            }

            // Sort the dates in ascending order
            dateList.Sort();

            // Write the sorted dates back to column B (index 1)
            for (int i = 0; i < dateList.Count; i++)
            {
                Cell outCell = sheet.Cells[i, 1];
                outCell.PutValue(dateList[i]);

                // Apply a standard short date format to the output cells
                Style style = outCell.GetStyle();
                style.Number = 14; // built‑in short date format
                outCell.SetStyle(style);
            }

            // Save the workbook
            workbook.Save(outputPath);
            Console.WriteLine($"Processing completed. Output saved to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Handle any unexpected errors gracefully
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}