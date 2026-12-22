using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (lifecycle rule)
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Put a numeric value into a cell
            Cell cell = sheet.Cells["A1"];
            cell.PutValue(1234.56);

            // Apply a built‑in currency format (e.g., $#,##0.00)
            Style currencyStyle = workbook.CreateStyle();
            currencyStyle.Number = 164; // Currency format index
            cell.SetStyle(currencyStyle);

            // Get the cell value as a formatted string, including the currency symbol
            string formattedValue = cell.StringValue; // uses the cell's style for formatting

            // Build a user‑friendly report line
            string reportLine = $"Total sales: {formattedValue}";
            Console.WriteLine(reportLine);

            // Save the workbook (lifecycle rule)
            workbook.Save("Report.xlsx");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}