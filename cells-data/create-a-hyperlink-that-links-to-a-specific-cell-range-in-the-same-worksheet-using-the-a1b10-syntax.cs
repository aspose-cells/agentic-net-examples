using System;
using System.Drawing;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // (Optional) Fill the target range with sample data
            sheet.Cells["A1"].PutValue("Start");
            sheet.Cells["B10"].PutValue("End");

            // Define the cell that will contain the hyperlink (C1)
            int hyperlinkRow = 0;      // Row index (0‑based) for C1
            int hyperlinkColumn = 2;   // Column index (0‑based) for C1

            // Add a hyperlink that points to the range A1:B10 in the same sheet
            // The '#A1:B10' syntax creates an internal link
            sheet.Hyperlinks.Add(hyperlinkRow, hyperlinkColumn, 1, 1, "#A1:B10");

            // Set the display text for the hyperlink
            sheet.Cells[hyperlinkRow, hyperlinkColumn].PutValue("Go to A1:B10");

            // Apply typical hyperlink styling (blue and underlined)
            Style hyperlinkStyle = workbook.CreateStyle();
            hyperlinkStyle.Font.Color = Color.Blue;
            hyperlinkStyle.Font.Underline = FontUnderlineType.Single;
            sheet.Cells[hyperlinkRow, hyperlinkColumn].SetStyle(hyperlinkStyle);

            // Save the workbook
            workbook.Save("HyperlinkInternalRange.xlsx");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}