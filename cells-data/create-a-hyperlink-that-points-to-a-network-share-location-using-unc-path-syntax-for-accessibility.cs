using System;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet sheet = workbook.Worksheets[0];

            // UNC path to the network share.
            // Example: \\ServerName\SharedFolder\Document.pdf
            string uncPath = @"\\ServerName\SharedFolder\Document.pdf";

            // Set the display text in cell A1.
            Cell displayCell = sheet.Cells["A1"];
            displayCell.PutValue("Open Document");

            // Add a hyperlink that points to the UNC location.
            // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
            sheet.Hyperlinks.Add(0, 0, 1, 1, uncPath);

            // Verify that the hyperlink was added.
            Hyperlink addedLink = sheet.Hyperlinks[0];
            Console.WriteLine("Hyperlink added:");
            Console.WriteLine($"  Address : {addedLink.Address}");

            // Save the workbook to a file.
            string outputPath = "HyperlinkUNC.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            // Output any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}