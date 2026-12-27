using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfBookmarkNamedDestinationDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // 2. Populate some data in the worksheet
                sheet.Cells["A1"].PutValue("Header 1");
                sheet.Cells["B1"].PutValue("Header 2");
                sheet.Cells["C1"].PutValue("Header 3");

                for (int row = 2; row <= 10; row++)
                {
                    sheet.Cells[$"A{row}"].PutValue($"Item {row - 1}");
                    sheet.Cells[$"B{row}"].PutValue(row * 10);
                    sheet.Cells[$"C{row}"].PutValue(row * 100);
                }

                // 3. Define a named range that we want the bookmark to point to
                //    The range covers cells A5:C7
                string rangeName = "ImportantSection";
                string rangeRef = $"='{sheet.Name}'!$A$5:$C$7";
                int nameIndex = workbook.Worksheets.Names.Add(rangeName);
                workbook.Worksheets.Names[nameIndex].RefersTo = rangeRef;

                // 4. Create a PDF bookmark entry
                //    Destination is the first cell of the range (A5)
                //    DestinationName is a custom name that will become a named destination in the PDF
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Go to Important Section",
                    Destination = sheet.Cells["A5"],
                    DestinationName = "ImportantSectionDest",
                    IsOpen = true,
                    IsCollapse = false,
                    SubEntry = new ArrayList()
                };

                // (Optional) Add a sub‑bookmark that points to another cell
                PdfBookmarkEntry subBookmark = new PdfBookmarkEntry
                {
                    Text = "Summary Cell",
                    Destination = sheet.Cells["B10"],
                    DestinationName = "SummaryCellDest",
                    IsOpen = true
                };
                rootBookmark.SubEntry.Add(subBookmark);

                // 5. Configure PDF save options with the bookmark structure
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Attach the bookmark hierarchy to the PDF
                    Bookmark = rootBookmark,

                    // Optional: one page per worksheet for easier navigation
                    OnePagePerSheet = true
                };

                // 6. Save the workbook as PDF
                string outputPdf = "PdfBookmarkNamedDestinationDemo.pdf";
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPdf}'.");
                Console.WriteLine("Open the PDF and use the bookmarks pane to navigate to the defined sections.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF with bookmarks:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}