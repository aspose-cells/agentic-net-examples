// Title: Add PDF bookmarks with stable destination names to a worksheet using Aspose.Cells for .NET
// Common Searches: how to create PDF bookmarks with destination names in Aspose.Cells C# | Aspose.Cells add hierarchical PDF bookmarks to worksheet cells | set stable destination name for PDF bookmark using PdfBookmarkEntry in C# | save workbook as PDF with custom bookmark hierarchy Aspose.Cells .NET
// Tags: Aspose.Cells PdfBookmarkEntry destination name | PDF bookmark hierarchy Aspose.Cells | C# workbook to PDF with bookmarks | PdfSaveOptions bookmark configuration | stable PDF bookmark destination Aspose.Cells

using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The example creates a new workbook, adds a worksheet named "Report", populates cells A1‑A3, defines a root PdfBookmarkEntry that points to cell A1 with a stable destination name, adds child bookmarks for cells A2 and A3, assigns the bookmark hierarchy to PdfSaveOptions, and saves the workbook as a PDF containing the defined bookmarks.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();

            // Add a worksheet that will hold the content for the bookmark
            int sheetIndex = workbook.Worksheets.Add();
            Worksheet sheet = workbook.Worksheets[sheetIndex];
            sheet.Name = "Report";

            // Populate some cells that will serve as bookmark destinations
            sheet.Cells["A1"].PutValue("Report Title");
            sheet.Cells["A2"].PutValue("Section 1");
            sheet.Cells["A3"].PutValue("Section 2");

            // Define a stable destination name for the root bookmark
            const string rootDestinationName = "ReportTitleDest";

            // Create the root PdfBookmarkEntry
            PdfBookmarkEntry rootEntry = new PdfBookmarkEntry
            {
                Text = "Report",
                Destination = sheet.Cells["A1"],          // Cell that the bookmark points to
                DestinationName = rootDestinationName,   // Stable name for the destination
                IsOpen = true,                           // Expand this node when PDF is opened
                SubEntry = new ArrayList()               // Container for child entries
            };

            // Create a child bookmark for Section 1
            PdfBookmarkEntry section1 = new PdfBookmarkEntry
            {
                Text = "Section 1",
                Destination = sheet.Cells["A2"],
                DestinationName = "Section1Dest"
            };

            // Create a child bookmark for Section 2
            PdfBookmarkEntry section2 = new PdfBookmarkEntry
            {
                Text = "Section 2",
                Destination = sheet.Cells["A3"],
                DestinationName = "Section2Dest"
            };

            // Add child entries to the root
            rootEntry.SubEntry.Add(section1);
            rootEntry.SubEntry.Add(section2);

            // Configure PDF save options to include the bookmark hierarchy
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Bookmark = rootEntry
            };

            // Save the workbook as a PDF with the defined bookmarks
            string outputFile = "ReportWithBookmarks.pdf";
            workbook.Save(outputFile, pdfOptions);

            Console.WriteLine($"PDF successfully saved to '{outputFile}'.");
            Console.WriteLine($"Root bookmark destination name: {rootEntry.DestinationName}");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
