// Title: Add a PdfBookmarkEntry to a workbook’s PdfBookmarks collection and export the workbook to PDF with hierarchical bookmarks using Aspose.Cells in C#
// Common Searches: how to add a PdfBookmarkEntry to a workbook's PdfBookmarks collection before saving as PDF using Aspose.Cells C# | Aspose.Cells C# create hierarchical PDF bookmarks from Excel worksheets | C# export Excel workbook to PDF with custom bookmarks using PdfSaveOptions | set root PdfBookmarkEntry for PDF export in Aspose.Cells | add PDF bookmarks to specific cells in an Aspose.Cells workbook C# example
// Tags: Aspose.Cells add PdfBookmarkEntry to workbook | PdfBookmarkEntry hierarchy Aspose.Cells C# | export workbook to PDF with bookmarks Aspose.Cells | PdfSaveOptions Bookmark property usage | create PDF bookmarks from Excel cells C#

using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a workbook with three worksheets, builds a hierarchical set of PdfBookmarkEntry objects that point to specific cells, assigns the root bookmark to PdfSaveOptions.Bookmark, and saves the workbook as a PDF containing the defined bookmarks.
class Program
{
    static void Main()
    {
        try
        {
            // -------------------------------------------------------------
            // 1. Create a new workbook and add worksheets with sample data
            // -------------------------------------------------------------
            Workbook workbook = new Workbook();

            // First worksheet (default)
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "FirstSheet";
            sheet1.Cells["A1"].PutValue("Content of the first sheet");

            // Second worksheet
            Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");
            sheet2.Cells["A1"].PutValue("Content of the second sheet");

            // Third worksheet
            Worksheet sheet3 = workbook.Worksheets.Add("ThirdSheet");
            sheet3.Cells["A1"].PutValue("Content of the third sheet");

            // -------------------------------------------------------------
            // 2. Build a PDF bookmark hierarchy using PdfBookmarkEntry objects
            // -------------------------------------------------------------
            PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
            {
                Text = "Workbook Overview",
                Destination = sheet1.Cells["A1"],
                IsOpen = true,
                SubEntry = new ArrayList()
            };

            PdfBookmarkEntry child1 = new PdfBookmarkEntry
            {
                Text = "Second Sheet",
                Destination = sheet2.Cells["A1"]
            };

            PdfBookmarkEntry child2 = new PdfBookmarkEntry
            {
                Text = "Third Sheet",
                Destination = sheet3.Cells["A1"],
                SubEntry = new ArrayList()
            };

            PdfBookmarkEntry subChild = new PdfBookmarkEntry
            {
                Text = "Details in Third Sheet",
                Destination = sheet3.Cells["A1"]
            };
            child2.SubEntry.Add(subChild);

            // Assemble the hierarchy
            rootBookmark.SubEntry.Add(child1);
            rootBookmark.SubEntry.Add(child2);

            // -------------------------------------------------------------
            // 3. Assign the bookmark hierarchy to PDF save options
            // -------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // The Bookmark property expects the root PdfBookmarkEntry
                Bookmark = rootBookmark
            };

            // -------------------------------------------------------------
            // 4. Export the workbook to PDF – the bookmarks will be embedded
            // -------------------------------------------------------------
            string outputPath = "WorkbookWithBookmarks.pdf";
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully saved to '{outputPath}' with bookmarks.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
