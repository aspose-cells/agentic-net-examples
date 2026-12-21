// Title: Create a nested PDF bookmark hierarchy from an Excel workbook with Aspose.Cells in C#
// Common Searches: C# code to add child PdfBookmarkEntry objects under a parent bookmark in Aspose.Cells | How to generate PDF with hierarchical bookmarks from multiple worksheets using Aspose.Cells | Aspose.Cells PdfSaveOptions bookmark tree example for .NET | Add sub‑bookmarks to PDF generated from Excel using Aspose.Cells C# | Set one page per sheet and custom PDF bookmarks with Aspose.Cells | Create PDF navigation outline from Excel cells with Aspose.Cells PdfBookmarkEntry
// Tags: Aspose.Cells PDF bookmark hierarchy C# | PdfBookmarkEntry child entries Aspose.Cells | PdfSaveOptions bookmark tree .NET | Excel worksheet to PDF navigation bookmarks | OnePagePerSheet option Aspose.Cells | Nested PDF bookmarks generation C#

using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfBookmarkHierarchyDemo
{
    // The sample creates a workbook with three worksheets, builds a root PdfBookmarkEntry and adds child and sub‑child entries linked to specific cells, assigns the hierarchy to PdfSaveOptions.Bookmark, enables one page per sheet, and saves the result as a PDF with a navigable bookmark outline.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and add three worksheets
                Workbook workbook = new Workbook();
                workbook.Worksheets.Add("Section1");
                workbook.Worksheets.Add("Section2");
                workbook.Worksheets.Add("Section3");

                // Populate each worksheet with a title cell
                workbook.Worksheets[0].Cells["A1"].PutValue("Content of Section 1");
                workbook.Worksheets[1].Cells["A1"].PutValue("Content of Section 2");
                workbook.Worksheets[2].Cells["A1"].PutValue("Content of Section 3");

                // -------------------------------------------------
                // Build PDF bookmark hierarchy
                // -------------------------------------------------

                // Root bookmark (will appear as the top level entry)
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Document Overview",
                    Destination = workbook.Worksheets[0].Cells["A1"], // link to first sheet
                    IsOpen = true,
                    SubEntry = new ArrayList()
                };

                // First child bookmark
                PdfBookmarkEntry child1 = new PdfBookmarkEntry
                {
                    Text = "Section 1",
                    Destination = workbook.Worksheets[0].Cells["A1"],
                    IsOpen = true
                };

                // Second child bookmark with its own sub‑children
                PdfBookmarkEntry child2 = new PdfBookmarkEntry
                {
                    Text = "Section 2",
                    Destination = workbook.Worksheets[1].Cells["A1"],
                    IsOpen = false,
                    SubEntry = new ArrayList()
                };

                // Sub‑child under Section 2
                PdfBookmarkEntry subChild21 = new PdfBookmarkEntry
                {
                    Text = "Sub‑section 2.1",
                    Destination = workbook.Worksheets[1].Cells["B1"]
                };

                PdfBookmarkEntry subChild22 = new PdfBookmarkEntry
                {
                    Text = "Sub‑section 2.2",
                    Destination = workbook.Worksheets[1].Cells["C1"]
                };

                // Add sub‑children to child2
                child2.SubEntry.Add(subChild21);
                child2.SubEntry.Add(subChild22);

                // Third child bookmark
                PdfBookmarkEntry child3 = new PdfBookmarkEntry
                {
                    Text = "Section 3",
                    Destination = workbook.Worksheets[2].Cells["A1"],
                    IsOpen = true
                };

                // Assemble hierarchy
                rootBookmark.SubEntry.Add(child1);
                rootBookmark.SubEntry.Add(child2);
                rootBookmark.SubEntry.Add(child3);

                // -------------------------------------------------
                // Configure PDF save options with the bookmark hierarchy
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Attach the root bookmark (the whole tree is reachable from here)
                    Bookmark = rootBookmark,
                    // Optional: one page per worksheet for clearer navigation
                    OnePagePerSheet = true
                };

                // Define output file path (relative to executable directory)
                string outputPath = "BookmarksDemo.pdf";

                // Save the workbook as PDF with the defined bookmarks
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at: {System.IO.Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while creating the PDF with bookmarks:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
