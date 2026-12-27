using Aspose.Cells;
using System;
using System.IO;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Define the cell where the hyperlink will be placed (A1)
            int row = 0;      // zero‑based index for row 1
            int column = 0;   // zero‑based index for column A

            // URL of the external PDF file
            string pdfUrl = "https://example.com/document.pdf";

            // Add a hyperlink to the specified cell (single cell range)
            // Using the overload that infers the hyperlink type from the address
            int hyperlinkIndex = sheet.Hyperlinks.Add(
                firstRow: row,
                firstColumn: column,
                totalRows: 1,
                totalColumns: 1,
                address: pdfUrl);

            // Retrieve the created hyperlink and set display text
            Hyperlink hyperlink = sheet.Hyperlinks[hyperlinkIndex];
            hyperlink.TextToDisplay = "Open PDF";

            // Define output file path
            string outputPath = "HyperlinkExample.xlsx";

            // Ensure the directory for the output file exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            // Save the workbook to a file
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{Path.GetFullPath(outputPath)}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}