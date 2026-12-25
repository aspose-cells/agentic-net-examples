using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Define the target cell (N3) and the email hyperlink
            const string targetCell = "N3";
            const string emailAddress = "mailto:support@example.com";

            // Convert the cell address to zero‑based row and column indices
            // Column N = 13 (A=0), Row 3 = 2
            int rowIndex = 2;
            int columnIndex = 13;

            // Add the hyperlink to the worksheet
            // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
            worksheet.Hyperlinks.Add(rowIndex, columnIndex, 1, 1, emailAddress);

            // Set the display text for the cell
            worksheet.Cells[targetCell].PutValue("Contact Support");

            // Save the workbook to disk
            const string outputPath = "EmailHyperlinkDemo.xlsx";
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved to \"{outputPath}\". Click cell N3 to open the default mail client.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}