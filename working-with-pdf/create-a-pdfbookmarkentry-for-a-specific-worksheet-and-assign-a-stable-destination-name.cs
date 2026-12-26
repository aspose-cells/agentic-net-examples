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
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Add a worksheet that will contain the content for bookmarks
                int sheetIndex = workbook.Worksheets.Add();
                Worksheet worksheet = workbook.Worksheets[sheetIndex];
                worksheet.Name = "Report";

                // Populate some cells that will serve as bookmark destinations
                worksheet.Cells["A1"].PutValue("Report Title");
                worksheet.Cells["A2"].PutValue("Section 1");
                worksheet.Cells["A3"].PutValue("Section 2");

                // ------------------------------------------------------------
                // Create a PdfBookmarkEntry hierarchy
                // ------------------------------------------------------------

                // Root bookmark entry (covers the whole document)
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Document Root",
                    Destination = worksheet.Cells["A1"],          // Destination cell
                    DestinationName = "RootDestination",          // Stable name for the destination
                    IsOpen = true,                                // Expanded by default
                    SubEntry = new ArrayList()                    // Container for child entries
                };

                // First child bookmark (Section 1)
                PdfBookmarkEntry section1 = new PdfBookmarkEntry
                {
                    Text = "Section 1",
                    Destination = worksheet.Cells["A2"],
                    DestinationName = "Section1Dest"
                };

                // Second child bookmark (Section 2)
                PdfBookmarkEntry section2 = new PdfBookmarkEntry
                {
                    Text = "Section 2",
                    Destination = worksheet.Cells["A3"],
                    DestinationName = "Section2Dest"
                };

                // Assemble the hierarchy
                rootBookmark.SubEntry.Add(section1);
                rootBookmark.SubEntry.Add(section2);

                // ------------------------------------------------------------
                // Configure PDF save options with the bookmark hierarchy
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Bookmark = rootBookmark,
                    OnePagePerSheet = true // optional: each sheet on its own PDF page
                };

                // Save the workbook as PDF with the defined bookmarks
                string outputPdf = "ReportWithBookmarks.pdf";
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"PDF successfully saved to: {outputPdf}");
                Console.WriteLine($"Root DestinationName: {rootBookmark.DestinationName}");
                Console.WriteLine($"Section 1 DestinationName: {section1.DestinationName}");
                Console.WriteLine($"Section 2 DestinationName: {section2.DestinationName}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}