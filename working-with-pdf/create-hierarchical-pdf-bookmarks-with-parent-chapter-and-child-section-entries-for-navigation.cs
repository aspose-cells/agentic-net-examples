using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add worksheets representing chapters
            Worksheet chapter1 = workbook.Worksheets[0];
            chapter1.Name = "Chapter 1";
            Worksheet chapter2 = workbook.Worksheets.Add("Chapter 2");
            Worksheet chapter3 = workbook.Worksheets.Add("Chapter 3");

            // Populate sample content for each chapter and its sections
            chapter1.Cells["A1"].PutValue("Chapter 1 – Introduction");
            chapter1.Cells["A2"].PutValue("Section 1.1");
            chapter1.Cells["A3"].PutValue("Section 1.2");

            chapter2.Cells["A1"].PutValue("Chapter 2 – Methods");
            chapter2.Cells["A2"].PutValue("Section 2.1");
            chapter2.Cells["A3"].PutValue("Section 2.2");

            chapter3.Cells["A1"].PutValue("Chapter 3 – Conclusion");
            chapter3.Cells["A2"].PutValue("Section 3.1");

            // Build the hierarchical PDF bookmark structure
            PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
            {
                Text = "Document Outline",
                IsOpen = true,
                SubEntry = new ArrayList()
            };

            // Chapter 1 bookmark and its sections
            PdfBookmarkEntry ch1Bookmark = new PdfBookmarkEntry
            {
                Text = "Chapter 1: Introduction",
                Destination = chapter1.Cells["A1"],
                IsOpen = true,
                SubEntry = new ArrayList()
            };
            PdfBookmarkEntry ch1Sec1 = new PdfBookmarkEntry
            {
                Text = "Section 1.1",
                Destination = chapter1.Cells["A2"]
            };
            PdfBookmarkEntry ch1Sec2 = new PdfBookmarkEntry
            {
                Text = "Section 1.2",
                Destination = chapter1.Cells["A3"]
            };
            ch1Bookmark.SubEntry.Add(ch1Sec1);
            ch1Bookmark.SubEntry.Add(ch1Sec2);

            // Chapter 2 bookmark and its sections
            PdfBookmarkEntry ch2Bookmark = new PdfBookmarkEntry
            {
                Text = "Chapter 2: Methods",
                Destination = chapter2.Cells["A1"],
                IsOpen = false,
                SubEntry = new ArrayList()
            };
            PdfBookmarkEntry ch2Sec1 = new PdfBookmarkEntry
            {
                Text = "Section 2.1",
                Destination = chapter2.Cells["A2"]
            };
            PdfBookmarkEntry ch2Sec2 = new PdfBookmarkEntry
            {
                Text = "Section 2.2",
                Destination = chapter2.Cells["A3"]
            };
            ch2Bookmark.SubEntry.Add(ch2Sec1);
            ch2Bookmark.SubEntry.Add(ch2Sec2);

            // Chapter 3 bookmark and its section
            PdfBookmarkEntry ch3Bookmark = new PdfBookmarkEntry
            {
                Text = "Chapter 3: Conclusion",
                Destination = chapter3.Cells["A1"],
                IsOpen = true,
                SubEntry = new ArrayList()
            };
            PdfBookmarkEntry ch3Sec1 = new PdfBookmarkEntry
            {
                Text = "Section 3.1",
                Destination = chapter3.Cells["A2"]
            };
            ch3Bookmark.SubEntry.Add(ch3Sec1);

            // Assemble the root hierarchy
            rootBookmark.SubEntry.Add(ch1Bookmark);
            rootBookmark.SubEntry.Add(ch2Bookmark);
            rootBookmark.SubEntry.Add(ch3Bookmark);

            // Configure PDF save options with the bookmark hierarchy
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Bookmark = rootBookmark,
                OnePagePerSheet = true // optional: each sheet on its own PDF page
            };

            // Save the workbook as PDF with hierarchical bookmarks
            string outputPath = "HierarchicalBookmarks.pdf";
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}