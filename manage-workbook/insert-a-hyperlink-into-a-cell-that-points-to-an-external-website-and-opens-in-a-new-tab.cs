// Title: Add an external URL hyperlink to cell A1 that opens in a new browser tab using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add hyperlink to Excel cell that opens in new tab | how to set hyperlink display text and screen tip with Aspose.Cells .NET | Aspose.Cells example for linking a cell to an external website | save Excel workbook with clickable link using Aspose.Cells C# | using Hyperlinks.Add to create external URL links in Aspose.Cells
// Tags: Aspose.Cells add external hyperlink | C# Excel hyperlink TextToDisplay | Aspose.Cells set hyperlink ScreenTip | Hyperlinks.Add method usage | save XLSX with hyperlink Aspose.Cells

using System;
using Aspose.Cells;

namespace HyperlinkDemo
{
    // Demonstrates creating a new XLSX workbook, inserting a hyperlink to https://www.example.com in cell A1, configuring the displayed text and tooltip, and saving the file as HyperlinkDemo.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the cell range for the hyperlink (A1)
                int firstRow = 0;      // zero‑based index for row 1
                int firstColumn = 0;   // zero‑based index for column A
                int totalRows = 1;     // height of the hyperlink range (1 row)
                int totalColumns = 1;  // width of the hyperlink range (1 column)

                // URL to link to
                string url = "https://www.example.com";

                // Add the hyperlink; the method returns the index of the new hyperlink
                int hyperlinkIndex = worksheet.Hyperlinks.Add(firstRow, firstColumn, totalRows, totalColumns, url);

                // Retrieve the hyperlink object to set additional properties
                Hyperlink hyperlink = worksheet.Hyperlinks[hyperlinkIndex];

                // Set the text that will be displayed in the cell
                hyperlink.TextToDisplay = "Visit Example.com";

                // Set a screen tip (tooltip) that appears when the mouse hovers over the link
                hyperlink.ScreenTip = "Click to open Example.com in a new tab";

                // Save the workbook to a file
                string outputPath = "HyperlinkDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine($"Hyperlink added to cell A1 pointing to '{url}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
