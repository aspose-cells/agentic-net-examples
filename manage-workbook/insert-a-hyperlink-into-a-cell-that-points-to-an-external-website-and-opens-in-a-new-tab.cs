// Title: Add an external hyperlink to cell A1 that opens in a new browser tab using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add hyperlink to a specific cell that opens in a new tab | How to set a screen tip for an Excel hyperlink with Aspose.Cells .NET | Aspose.Cells .NET example for inserting an external URL into a worksheet cell | Create a clickable link in an Excel file using Aspose.Cells C# | Save a workbook with a hyperlink using Aspose.Cells SaveFormat.Xlsx
// Tags: Aspose.Cells add external hyperlink to Excel cell | worksheet.Hyperlinks.Add C# example | Excel hyperlink new tab Aspose.Cells | set hyperlink screen tip Aspose.Cells | save workbook with hyperlink Xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace HyperlinkDemo
{
    // The sample creates a new workbook, writes "Visit Aspose" in cell A1, adds an external hyperlink to https://www.aspose.com that opens in a new browser tab, assigns a screen tip, and saves the file as HyperlinkDemo.xlsx using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // Define the cell where the hyperlink will be placed (A1)
                const int row = 0;      // Zero‑based index for row 1
                const int column = 0;   // Zero‑based index for column A

                // Put display text into the cell
                worksheet.Cells[row, column].PutValue("Visit Aspose");

                // Add a hyperlink that covers the single cell A1
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
                int hyperlinkIndex = worksheet.Hyperlinks.Add(row, column, 1, 1,
                    "https://www.aspose.com");

                // Retrieve the created hyperlink object
                Hyperlink hyperlink = worksheet.Hyperlinks[hyperlinkIndex];

                // Optional: add a screen tip
                hyperlink.ScreenTip = "Click to open Aspose website";

                // Save the workbook
                string outputPath = "HyperlinkDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Hyperlink added to cell A1.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
