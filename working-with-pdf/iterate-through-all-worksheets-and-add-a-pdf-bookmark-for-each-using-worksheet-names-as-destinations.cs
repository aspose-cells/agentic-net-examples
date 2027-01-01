// Title: Add a PDF bookmark for each Excel worksheet using its name as the destination with Aspose.Cells in C#
// Common Searches: how to generate PDF bookmarks from each worksheet name using Aspose.Cells C# | Aspose.Cells C# add bookmarks to PDF for all sheets | set worksheet A1 as PDF bookmark destination with Aspose.Cells | save Excel workbook as PDF with a bookmark hierarchy in .NET | iterate through worksheets and create PDF bookmarks Aspose.Cells example | C# code to assign PdfBookmarkEntry to PdfSaveOptions
// Tags: Aspose.Cells PDF bookmark creation | worksheet-to-PDF bookmark mapping | PdfSaveOptions Bookmark property usage | PdfBookmarkEntry hierarchy C# | Excel sheet name as PDF bookmark destination | C# iterate worksheets add PDF bookmarks

using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfBookmarks
{
    // The sample loads an Excel workbook, ensures at least one worksheet exists, creates a root PdfBookmarkEntry, and then loops through every worksheet. For each sheet it writes the sheet name to cell A1, creates a PdfBookmarkEntry that points to that cell, and adds the entry to the root. The root bookmark hierarchy is assigned to PdfSaveOptions.Bookmark, and the workbook is saved as a PDF with a bookmark for each worksheet.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the source Excel file. Change as needed.
            const string inputPath = "input.xlsx";
            // Path for the generated PDF file.
            const string outputPath = "output.pdf";

            try
            {
                // Load the workbook (if the file does not exist, a new workbook will be created).
                Workbook workbook = System.IO.File.Exists(inputPath) ? new Workbook(inputPath) : new Workbook();

                // Ensure there is at least one worksheet.
                if (workbook.Worksheets.Count == 0)
                {
                    workbook.Worksheets.Add();
                }

                // Create the root bookmark entry that will contain all worksheet bookmarks.
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Worksheets",
                    IsOpen = true,
                    SubEntry = new ArrayList()
                };

                // Iterate through all worksheets and create a bookmark for each.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Use cell A1 of the worksheet as the bookmark destination.
                    // Optionally write the worksheet name into the cell so the destination is visible.
                    Cell destCell = sheet.Cells["A1"];
                    destCell.PutValue(sheet.Name);

                    PdfBookmarkEntry sheetBookmark = new PdfBookmarkEntry
                    {
                        Text = sheet.Name,
                        Destination = destCell,
                        IsOpen = true
                    };

                    // Add the sheet bookmark to the root's sub‑entries.
                    rootBookmark.SubEntry.Add(sheetBookmark);
                }

                // Configure PDF save options and assign the bookmark hierarchy.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // The Bookmark property holds the root of the bookmark tree.
                    Bookmark = rootBookmark
                };

                // Save the workbook as PDF with the defined bookmarks.
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF file created successfully at '{outputPath}'.");
                Console.WriteLine("Bookmarks have been added for each worksheet using their names as destinations.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF with bookmarks:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
