using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet and rename it
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Links";

            // Put display text in the cell where the hyperlink will be placed
            const string linkCellAddress = "A1";
            sheet.Cells[linkCellAddress].PutValue("Open External Document");

            // Add a hyperlink to an external document (e.g., a PDF on the web)
            // Hyperlinks.Add(row, column, totalRows, totalColumns, address)
            // Here we add a hyperlink that covers a single cell (A1).
            string externalUrl = "https://example.com/documents/sample.pdf";
            sheet.Hyperlinks.Add(0, 0, 1, 1, externalUrl);

            // Freeze the first row (row 1) so the hyperlink remains visible while scrolling
            // FreezePanes(row, column, freezedRows, freezedColumns)
            // Freeze at cell A2 (row index 1) with 1 frozen row and 0 frozen columns.
            sheet.FreezePanes(1, 0, 1, 0);

            // Save the workbook
            string outputFile = "HyperlinkAndFreeze.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook saved as '{outputFile}'.");
            Console.WriteLine("Hyperlink added to cell A1 and the first row is frozen for quick access.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}