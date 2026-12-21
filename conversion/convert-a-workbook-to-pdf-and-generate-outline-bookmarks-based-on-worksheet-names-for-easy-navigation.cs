// Title: Create a PDF from an Excel workbook with outline bookmarks for each worksheet using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# generate PDF outline bookmarks from worksheet names | How to add worksheet bookmarks when saving Excel as PDF with Aspose.Cells | C# convert .xlsx to .pdf and include sheet name bookmarks using PdfSaveOptions | Set PDF bookmark destination to a specific cell with Aspose.Cells | Create PDF bookmarks hierarchy from multiple worksheets in .NET
// Tags: Aspose.Cells PDFSaveOptions bookmark hierarchy | Excel to PDF conversion with worksheet outline bookmarks | C# set PDF bookmark destination cell A1 | Generate PDF outline from multiple worksheets using Aspose.Cells | Save workbook as PDF with navigation bookmarks .NET

using System;
using System.Collections;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorkbookToPdfWithBookmarks
{
    // The example loads an Excel workbook, builds a PdfBookmarkEntry tree where each worksheet name links to cell A1, assigns this hierarchy to PdfSaveOptions.Bookmark, and saves the workbook as a PDF containing outline bookmarks for easy navigation.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorkbookToPdfWithBookmarks <input.xlsx> <output.pdf>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input workbook exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook from the specified file
                Workbook workbook = new Workbook(inputPath);

                // Create PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Build the bookmark hierarchy based on worksheet names
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    // When Text is null or empty, the root itself is hidden and its children appear at top level
                    Text = null,
                    SubEntry = new ArrayList(),
                    IsOpen = true
                };

                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Use cell A1 of each sheet as the destination for the bookmark.
                    PdfBookmarkEntry sheetBookmark = new PdfBookmarkEntry
                    {
                        Text = sheet.Name,
                        Destination = sheet.Cells["A1"]
                    };

                    rootBookmark.SubEntry.Add(sheetBookmark);
                }

                // Assign the constructed bookmark tree to the PDF options
                pdfOptions.Bookmark = rootBookmark;

                // Save the workbook as PDF with the defined bookmarks
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook \"{inputPath}\" successfully converted to PDF \"{outputPath}\" with {workbook.Worksheets.Count} bookmarks.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
