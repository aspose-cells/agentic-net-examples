// Title: How to add a PdfBookmarkEntry to Workbook.PdfBookmarks before exporting to PDF with Aspose.Cells for .NET
// Common Searches: Aspose.Cells add PdfBookmarkEntry to workbook PdfBookmarks collection C# | C# export Excel workbook to PDF with bookmark hierarchy using Aspose.Cells | set PDF outline entries from Excel cells before saving with Aspose.Cells | how to include PDF bookmarks when saving a workbook as PDF in .NET | Aspose.Cells PdfSaveOptions Bookmark property example with child entries
// Tags: add PdfBookmarkEntry to Workbook.PdfBookmarks | Aspose.Cells export workbook to PDF with bookmarks | PdfSaveOptions Bookmark hierarchy C# | create PDF outline from Excel cells Aspose.Cells | set PDF bookmark destination cell Aspose.Cells

using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfBookmarkDemo
{
    // This example demonstrates creating a workbook with three worksheets, defining a root PdfBookmarkEntry and child entries that point to specific cells, adding the root entry to the workbook's PdfBookmarks collection, assigning the hierarchy to PdfSaveOptions.Bookmark, and then saving the workbook as a PDF with a functional bookmark outline.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and add three worksheets
                Workbook workbook = new Workbook();
                workbook.Worksheets.Add("Sheet1");
                workbook.Worksheets.Add("Sheet2");
                workbook.Worksheets.Add("Sheet3");

                // Populate cells that will serve as bookmark destinations
                workbook.Worksheets[0].Cells["A1"].PutValue("First Sheet - Introduction");
                workbook.Worksheets[1].Cells["A1"].PutValue("Second Sheet - Details");
                workbook.Worksheets[2].Cells["A1"].PutValue("Third Sheet - Summary");

                // Create the root PDF bookmark entry
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Document Overview",
                    Destination = workbook.Worksheets[0].Cells["A1"],
                    IsOpen = true,
                    SubEntry = new ArrayList()
                };

                // Create child bookmarks
                PdfBookmarkEntry childBookmark1 = new PdfBookmarkEntry
                {
                    Text = "Details Section",
                    Destination = workbook.Worksheets[1].Cells["A1"],
                    IsOpen = false
                };

                PdfBookmarkEntry childBookmark2 = new PdfBookmarkEntry
                {
                    Text = "Summary Section",
                    Destination = workbook.Worksheets[2].Cells["A1"],
                    IsOpen = false
                };

                // Add child bookmarks to the root entry
                rootBookmark.SubEntry.Add(childBookmark1);
                rootBookmark.SubEntry.Add(childBookmark2);

                // Assign the bookmark hierarchy to PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Bookmark = rootBookmark
                };

                // Save the workbook as PDF with bookmarks
                string outputPath = "WorkbookWithBookmarks.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF file saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
