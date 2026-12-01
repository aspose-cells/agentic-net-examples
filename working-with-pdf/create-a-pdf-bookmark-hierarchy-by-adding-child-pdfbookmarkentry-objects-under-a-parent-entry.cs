// Title: Create a hierarchical PDF bookmark outline from an Excel workbook using Aspose.Cells PdfBookmarkEntry in C#
// Common Searches: how to add child PDF bookmarks with Aspose.Cells in C# | Aspose.Cells PdfBookmarkEntry nested bookmark hierarchy example | C# export Excel workbook to PDF with custom bookmark tree | set PdfSaveOptions.Bookmark to a multi‑level outline in Aspose.Cells | create PDF outline from multiple worksheets using Aspose.Cells
// Tags: Aspose.Cells PDF bookmark hierarchy | PdfBookmarkEntry child entries C# | nested PDF outline from Excel worksheets | PdfSaveOptions custom bookmark tree | export workbook to PDF with bookmarks

using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfBookmarkHierarchyDemo
{
    // The sample builds a Workbook with three sheets, creates a PdfBookmarkEntry tree (root, Section 1, Section 2 with a sub‑section), assigns it to PdfSaveOptions.Bookmark, and saves the workbook as a PDF that displays the defined hierarchical bookmarks.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook with three worksheets and put some sample data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Ensure we have three worksheets
                workbook.Worksheets.Add("Sheet2");
                workbook.Worksheets.Add("Sheet3");

                // Worksheet 1 (default)
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Cover";
                sheet1.Cells["A1"].PutValue("Cover Page");

                // Worksheet 2
                Worksheet sheet2 = workbook.Worksheets[1];
                sheet2.Cells["A1"].PutValue("Section 1 Content");

                // Worksheet 3
                Worksheet sheet3 = workbook.Worksheets[2];
                sheet3.Cells["A1"].PutValue("Section 2 Content");
                sheet3.Cells["B1"].PutValue("Sub‑section Content");

                // -----------------------------------------------------------------
                // 2. Build the PDF bookmark hierarchy
                // -----------------------------------------------------------------
                // Root bookmark (will appear as the top‑level entry in the PDF outline)
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Document Outline",
                    Destination = sheet1.Cells["A1"],
                    IsOpen = true,
                    SubEntry = new ArrayList()
                };

                // First child – points to Sheet2!A1
                PdfBookmarkEntry section1 = new PdfBookmarkEntry
                {
                    Text = "Section 1",
                    Destination = sheet2.Cells["A1"],
                    IsOpen = true
                };

                // Second child – points to Sheet3!A1 and will have its own sub‑entry
                PdfBookmarkEntry section2 = new PdfBookmarkEntry
                {
                    Text = "Section 2",
                    Destination = sheet3.Cells["A1"],
                    IsOpen = false,
                    SubEntry = new ArrayList()
                };

                // Sub‑child under Section 2 – points to Sheet3!B1
                PdfBookmarkEntry subSection = new PdfBookmarkEntry
                {
                    Text = "Section 2 – Subsection",
                    Destination = sheet3.Cells["B1"],
                    IsOpen = true
                };

                // Assemble the hierarchy
                section2.SubEntry.Add(subSection);
                rootBookmark.SubEntry.Add(section1);
                rootBookmark.SubEntry.Add(section2);

                // -----------------------------------------------------------------
                // 3. Configure PDF save options with the bookmark hierarchy
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Attach the root bookmark; Aspose.Cells will render the whole tree.
                    Bookmark = rootBookmark
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF
                // -----------------------------------------------------------------
                string outputPath = "BookmarksDemo.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
                Console.WriteLine("Open the PDF and view the bookmarks pane to see the hierarchy.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF with bookmarks:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
