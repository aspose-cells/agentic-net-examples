// Title: Highlight cells in column J (J1:J30) that match the dd/MM/yyyy date format using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# highlight cells with dd/MM/yyyy dates in column J | How to use regex to find and style date strings in a specific Excel range with Aspose.Cells | C# code to apply yellow background to cells matching a date pattern in J1:J30 | Iterate over rows 1‑30 in column J and format cells that contain exact date format using Aspose.Cells | Search for exact dd/MM/yyyy pattern in Excel column and change cell style with Aspose.Cells .NET
// Tags: Aspose.Cells regex date highlighting | apply style based on cell pattern Aspose.Cells | process column J range J1:J30 Aspose.Cells | validate dd/MM/yyyy format workbook C# | conditional formatting with regex Aspose.Cells

using System;
using System.Drawing;
using System.Text.RegularExpressions;
using Aspose.Cells;

// The example loads an Excel workbook, iterates through rows 1 to 30 of column J, uses a regular expression ^\d{2}/\d{2}/\d{4}$ to detect cells whose text exactly matches the dd/MM/yyyy date format, applies a solid yellow background style to those cells, and saves the updated workbook.
class Program
{
    static void Main()
    {
        // Path to the input workbook. Adjust the path as needed.
        const string inputPath = "input.xlsx";
        // Path where the modified workbook will be saved.
        const string outputPath = "output.xlsx";

        try
        {
            // Load the workbook.
            Workbook workbook = new Workbook(inputPath);

            // Work with the first worksheet (index 0).
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Regular expression for dates in the format dd/MM/yyyy.
            // ^ and $ ensure the whole cell content matches the pattern.
            string datePattern = @"^\d{2}/\d{2}/\d{4}$";

            // Column J is the 10th column, zero‑based index is 9.
            const int columnIndex = 9;
            // Rows 1 to 30 correspond to zero‑based indices 0 to 29.
            const int startRow = 0;
            const int endRow = 29;

            // Iterate through the specified range and highlight cells that match the pattern.
            for (int row = startRow; row <= endRow; row++)
            {
                Cell cell = cells[row, columnIndex];
                string cellText = cell.StringValue?.Trim() ?? string.Empty;

                if (Regex.IsMatch(cellText, datePattern))
                {
                    // Apply a yellow background to indicate a match.
                    Style style = cell.GetStyle();
                    style.ForegroundColor = Color.Yellow;
                    style.Pattern = BackgroundType.Solid;
                    cell.SetStyle(style);
                }
            }

            // Save the modified workbook.
            workbook.Save(outputPath);
            Console.WriteLine($"Processing completed. Modified file saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
