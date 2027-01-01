using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        // Create a new workbook
        Workbook workbook = new Workbook();

        // Access the first worksheet
        Worksheet worksheet = workbook.Worksheets[0];

        // Optionally put some display text in the target cell
        worksheet.Cells["H2"].PutValue("Example");

        // Add a hyperlink to cell H2 (row index 1, column index 7)
        // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
        worksheet.Hyperlinks.Add(1, 7, 1, 1, "https://example.com");

        // Save the workbook
        string outputPath = "HyperlinkExample.xlsx";
        workbook.Save(outputPath, SaveFormat.Xlsx);

        Console.WriteLine($"Workbook saved to '{outputPath}' with a hyperlink in cell H2.");
    }
}