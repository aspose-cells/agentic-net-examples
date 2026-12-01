// Title: Add a PDF bookmark that links to a named range in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create PDF bookmark that points to a named range | export Excel to PDF with a bookmark using a named destination in Aspose.Cells | set PdfBookmarkEntry DestinationName to a workbook named range in C# | how to configure PdfSaveOptions bookmark for a specific cell range with Aspose.Cells | C# generate PDF from workbook with bookmark navigating to B2:D4
// Tags: Aspose.Cells PDF bookmark with named destination | C# create PDF bookmark for Excel named range | PdfSaveOptions bookmark configuration Aspose.Cells | export workbook to PDF with cell range bookmark | named range reference in PDF bookmark Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfBookmarkWithNamedDestination
{
    // The example creates a workbook, defines a named range (MyRange) covering B2:D4, builds a PdfBookmarkEntry that uses the named destination, assigns it to PdfSaveOptions.Bookmark, and saves the workbook as a PDF with a bookmark that navigates directly to the specified range.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "DataSheet";

                // -----------------------------------------------------------------
                // 2. Populate some data that will be part of the target range
                // -----------------------------------------------------------------
                sheet.Cells["B2"].PutValue("Header 1");
                sheet.Cells["C2"].PutValue("Header 2");
                sheet.Cells["D2"].PutValue("Header 3");

                sheet.Cells["B3"].PutValue(10);
                sheet.Cells["C3"].PutValue(20);
                sheet.Cells["D3"].PutValue(30);

                sheet.Cells["B4"].PutValue(40);
                sheet.Cells["C4"].PutValue(50);
                sheet.Cells["D4"].PutValue(60);

                // -----------------------------------------------------------------
                // 3. Define a named range in the workbook (Excel level)
                // -----------------------------------------------------------------
                // The name "MyRange" will refer to the block B2:D4
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name excelName = workbook.Worksheets.Names[nameIndex];
                excelName.RefersTo = "='DataSheet'!$B$2:$D$4";

                // -----------------------------------------------------------------
                // 4. Create a PDF bookmark that points to the same range using a
                //    named destination reference.
                // -----------------------------------------------------------------
                // The Destination cell can be any cell inside the range; we use the
                // top‑left cell (B2). DestinationName ties the PDF bookmark to a
                // named destination that Aspose.Cells will create with the supplied name.
                PdfBookmarkEntry bookmark = new PdfBookmarkEntry
                {
                    Text = "View MyRange",
                    Destination = sheet.Cells["B2"],   // location of the bookmark
                    DestinationName = "MyRange",      // named destination reference
                    IsOpen = true                     // bookmark will be expanded when PDF opens
                };

                // -----------------------------------------------------------------
                // 5. Configure PDF save options and assign the bookmark structure
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Bookmark = bookmark
                };

                // -----------------------------------------------------------------
                // 6. Save the workbook as PDF
                // -----------------------------------------------------------------
                string outputPdf = "WorkbookWithNamedDestinationBookmark.pdf";
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"PDF successfully created: {outputPdf}");
                Console.WriteLine("The bookmark \"View MyRange\" navigates to the named range MyRange (B2:D4).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF bookmark:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
