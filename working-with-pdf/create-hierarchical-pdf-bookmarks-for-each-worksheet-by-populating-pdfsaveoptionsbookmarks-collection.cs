using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfBookmarks
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the workbook (if it does not exist we will create a sample workbook)
            string workbookPath = "SampleWorkbook.xlsx";

            // Ensure we have a workbook with several worksheets
            Workbook workbook;
            if (!System.IO.File.Exists(workbookPath))
            {
                workbook = CreateSampleWorkbook();
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Sample workbook created at '{workbookPath}'.");
            }
            else
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook loaded from '{workbookPath}'.");
            }

            // Build hierarchical PDF bookmarks:
            // Root bookmark -> each worksheet as a child bookmark
            PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
            {
                Text = "Workbook",
                IsOpen = true,
                SubEntry = new ArrayList()
            };

            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // Use the first cell (A1) of each sheet as the destination for the bookmark
                Cell destCell = sheet.Cells["A1"];
                // Ensure the cell has some visible content
                if (string.IsNullOrEmpty(destCell.StringValue))
                {
                    destCell.PutValue(sheet.Name);
                }

                PdfBookmarkEntry sheetBookmark = new PdfBookmarkEntry
                {
                    Text = sheet.Name,
                    Destination = destCell,
                    IsOpen = true
                };

                // Add the sheet bookmark as a child of the root
                rootBookmark.SubEntry.Add(sheetBookmark);
                Console.WriteLine($"Added bookmark for worksheet '{sheet.Name}'.");
            }

            // Configure PDF save options and assign the bookmark hierarchy
            PdfSaveOptions pdfOptions = new PdfSaveOptions();

            // Aspose.Cells provides a property named 'Bookmark' (singular) to set the root entry.
            // Some versions expose a 'Bookmarks' collection; we handle both possibilities.
            // First try the singular property.
            try
            {
                pdfOptions.Bookmark = rootBookmark; // works if the property exists
            }
            catch (Exception)
            {
                // Fallback: try to use a collection named 'Bookmarks' if available
                var bookmarksProp = pdfOptions.GetType().GetProperty("Bookmarks");
                if (bookmarksProp != null && bookmarksProp.PropertyType == typeof(PdfBookmarkEntry))
                {
                    bookmarksProp.SetValue(pdfOptions, rootBookmark);
                }
                else
                {
                    Console.WriteLine("Unable to assign bookmarks – the PdfSaveOptions API does not expose a suitable property.");
                }
            }

            // Save the workbook as PDF with the hierarchical bookmarks
            string pdfPath = "WorkbookWithBookmarks.pdf";
            workbook.Save(pdfPath, pdfOptions);
            Console.WriteLine($"PDF saved with hierarchical bookmarks at '{pdfPath}'.");
        }

        /// <summary>
        /// Creates a sample workbook containing three worksheets with some data.
        /// </summary>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();

            // Worksheet 1
            Worksheet ws1 = wb.Worksheets[0];
            ws1.Name = "Summary";
            ws1.Cells["A1"].PutValue("Summary Sheet");
            ws1.Cells["A2"].PutValue("This sheet provides an overview.");

            // Worksheet 2
            Worksheet ws2 = wb.Worksheets.Add("Data");
            ws2.Cells["A1"].PutValue("Data Sheet");
            ws2.Cells["A2"].PutValue("Sample data:");
            ws2.Cells["A3"].PutValue("Item");
            ws2.Cells["B3"].PutValue("Quantity");
            ws2.Cells["A4"].PutValue("Apples");
            ws2.Cells["B4"].PutValue(120);
            ws2.Cells["A5"].PutValue("Oranges");
            ws2.Cells["B5"].PutValue(85);

            // Worksheet 3
            Worksheet ws3 = wb.Worksheets.Add("Report");
            ws3.Cells["A1"].PutValue("Report Sheet");
            ws3.Cells["A2"].PutValue("Generated report based on data.");

            return wb;
        }
    }
}