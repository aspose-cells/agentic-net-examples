using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfBookmarkDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input Excel file path (change as needed)
            string inputPath = "input.xlsx";
            // Output PDF file path
            string outputPath = "output.pdf";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Create the root bookmark entry.
                // If Text is null, its children will be placed at the top level.
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = null,
                    SubEntry = new ArrayList(),
                    IsOpen = true
                };

                // Iterate through each worksheet and create a bookmark entry.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Use the first cell (A1) of the sheet as the destination.
                    // If A1 is empty you can choose any other cell.
                    Cell destinationCell = sheet.Cells["A1"];

                    // Create a bookmark entry for the current worksheet.
                    PdfBookmarkEntry sheetBookmark = new PdfBookmarkEntry
                    {
                        Text = sheet.Name,          // Bookmark title = worksheet name
                        Destination = destinationCell,
                        IsOpen = true
                    };

                    // Add the entry to the root's SubEntry collection.
                    rootBookmark.SubEntry.Add(sheetBookmark);
                }

                // Configure PDF save options with the bookmark hierarchy.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Assign the root bookmark (its children become top‑level bookmarks)
                    Bookmark = rootBookmark,
                    // Optional: one page per sheet makes navigation clearer
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF with bookmarks.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}