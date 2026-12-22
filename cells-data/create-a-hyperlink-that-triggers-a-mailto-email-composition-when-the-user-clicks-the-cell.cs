using Aspose.Cells;
using System;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Set the display text for the cell
            Cell cell = sheet.Cells["A1"];
            cell.PutValue("Send Email");

            // Add a mailto hyperlink to cell A1 (row 0, column 0)
            // The Hyperlinks.Add method expects the hyperlink address as a string.
            sheet.Hyperlinks.Add(0, 0, 1, 1, "mailto:someone@example.com");

            // Save the workbook to a file
            workbook.Save("HyperlinkMailto.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}