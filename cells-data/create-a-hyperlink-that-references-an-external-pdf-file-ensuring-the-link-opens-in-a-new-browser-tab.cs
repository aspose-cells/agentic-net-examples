using System;
using Aspose.Cells;

namespace HyperlinkToPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to the output Excel file
                const string outputFile = "HyperlinkToPdfDemo.xlsx";

                // URL of the external PDF file
                const string pdfUrl = "https://www.example.com/documents/sample.pdf";

                // Create a new workbook
                Workbook workbook = new Workbook();

                // Get the first worksheet and name it
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Links";

                // Add descriptive text
                sheet.Cells["A1"].PutValue("Open PDF in new tab:");

                // Add a hyperlink to cell B1 that points to the external PDF
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
                int hyperlinkIndex = sheet.Hyperlinks.Add(0, 1, 1, 1, pdfUrl);

                // Retrieve the created hyperlink object
                Hyperlink hyperlink = sheet.Hyperlinks[hyperlinkIndex];

                // Set the display text (what the user sees)
                hyperlink.TextToDisplay = "View PDF";

                // (Optional) Add a screen tip that appears when the mouse hovers over the link
                hyperlink.ScreenTip = "Click to open the PDF in a new browser tab";

                // Save the workbook to an XLSX file
                workbook.Save(outputFile, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputFile}'.");
                Console.WriteLine($"Cell B1 contains a hyperlink to '{pdfUrl}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}