// Title: Add a PDF bookmark that links to the first visible cell of a worksheet using a named destination with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# create PDF bookmark to first visible worksheet cell | how to set a named destination for a PDF bookmark from a cell in Aspose.Cells | find first non‑hidden row and column in Aspose.Cells and add PDF bookmark | save workbook as PDF with bookmark pointing to specific cell using Aspose.Cells | C# Aspose.Cells PDFSaveOptions bookmark to a cell after hiding rows and columns
// Tags: PDF bookmark from worksheet cell Aspose.Cells | named destination bookmark Aspose.Cells PDF | detect first visible cell Aspose.Cells C# | PdfSaveOptions bookmark setup C# | hide rows columns first visible cell Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfBookmarkDemo
{
    // The example scans a worksheet to locate the first non‑hidden row and column, returns that cell, and then creates a PdfBookmarkEntry that points to the cell using a named destination. The bookmark is attached to PdfSaveOptions, and the workbook is saved as a PDF containing the bookmark that navigates directly to the first visible cell.
    class Program
    {
        private static Cell GetFirstVisibleCell(Worksheet sheet)
        {
            // Determine the first non‑hidden row
            int firstRow = -1;
            for (int r = 0; r <= sheet.Cells.MaxDataRow; r++)
            {
                if (!sheet.Cells.Rows[r].IsHidden)
                {
                    firstRow = r;
                    break;
                }
            }

            // Determine the first non‑hidden column
            int firstColumn = -1;
            for (int c = 0; c <= sheet.Cells.MaxDataColumn; c++)
            {
                if (!sheet.Cells.Columns[c].IsHidden)
                {
                    firstColumn = c;
                    break;
                }
            }

            if (firstRow >= 0 && firstColumn >= 0)
            {
                return sheet.Cells[firstRow, firstColumn];
            }

            return null;
        }

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a sample workbook and manipulate visibility to test.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DemoSheet";

                // Populate some data
                sheet.Cells["A1"].PutValue("Hidden Row/Column");
                sheet.Cells["B2"].PutValue("First Visible Cell");
                sheet.Cells["C3"].PutValue("Another Cell");

                // Hide first row and first column to make B2 the first visible cell
                sheet.Cells.Rows[0].IsHidden = true;      // Row 1 (A)
                sheet.Cells.Columns[0].IsHidden = true;   // Column A

                // -----------------------------------------------------------------
                // 2. Locate the first visible cell.
                // -----------------------------------------------------------------
                Cell firstVisible = GetFirstVisibleCell(sheet);
                if (firstVisible == null)
                {
                    Console.WriteLine("No visible cell found in the worksheet.");
                    return;
                }

                Console.WriteLine($"First visible cell is {firstVisible.Name} with value \"{firstVisible.StringValue}\".");

                // -----------------------------------------------------------------
                // 3. Create a PDF bookmark that points to this cell using a named destination.
                // -----------------------------------------------------------------
                PdfBookmarkEntry bookmark = new PdfBookmarkEntry
                {
                    Text = "Go to First Visible Cell",
                    Destination = firstVisible,
                    DestinationName = "FirstCellDestination", // Named destination
                    IsOpen = true
                };

                // -----------------------------------------------------------------
                // 4. Configure PDF save options with the bookmark.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Bookmark = bookmark
                };

                // -----------------------------------------------------------------
                // 5. Save the workbook as PDF.
                // -----------------------------------------------------------------
                string outputPath = "FirstVisibleCellBookmark.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to \"{outputPath}\" with the bookmark.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
