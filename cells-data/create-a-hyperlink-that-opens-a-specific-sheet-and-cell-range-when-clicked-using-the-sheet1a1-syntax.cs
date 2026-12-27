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

            // Rename the first worksheet to "Sheet1"
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "Sheet1";

            // Add a second worksheet named "Sheet2"
            Worksheet sheet2 = workbook.Worksheets.Add("Sheet2");

            // Put some sample data in Sheet1!A1 (the target of the hyperlink)
            sheet1.Cells["A1"].PutValue("Target Cell in Sheet1");

            // In Sheet2, create a hyperlink in cell B2 that points to Sheet1!A1
            // Use the overload that specifies row, column, row count, column count, and the hyperlink address
            // B2 corresponds to row index 1 and column index 1 (zero‑based)
            sheet2.Hyperlinks.Add(1, 1, 1, 1, "#Sheet1!A1");

            // Set the display text for the hyperlink
            sheet2.Cells["B2"].PutValue("Click here to jump to Sheet1!A1");

            // Save the workbook to a file
            workbook.Save("Hyperlink_InternalLink.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}