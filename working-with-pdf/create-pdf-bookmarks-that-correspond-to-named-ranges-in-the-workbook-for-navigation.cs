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
            // -----------------------------------------------------------------
            // 1. Create a sample workbook and populate some data.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "DataSheet";

            // Fill cells with sample data
            sheet.Cells["A1"].PutValue("Product");
            sheet.Cells["B1"].PutValue("Q1");
            sheet.Cells["C1"].PutValue("Q2");
            sheet.Cells["D1"].PutValue("Q3");
            sheet.Cells["E1"].PutValue("Q4");

            sheet.Cells["A2"].PutValue("Apples");
            sheet.Cells["B2"].PutValue(120);
            sheet.Cells["C2"].PutValue(150);
            sheet.Cells["D2"].PutValue(130);
            sheet.Cells["E2"].PutValue(170);

            sheet.Cells["A3"].PutValue("Oranges");
            sheet.Cells["B3"].PutValue(80);
            sheet.Cells["C3"].PutValue(95);
            sheet.Cells["D3"].PutValue(100);
            sheet.Cells["E3"].PutValue(110);

            // -----------------------------------------------------------------
            // 2. Define named ranges that we want to expose as PDF bookmarks.
            // -----------------------------------------------------------------
            NameCollection names = workbook.Worksheets.Names;

            // Header range
            int headerIdx = names.Add("Header");
            Name headerName = names[headerIdx];
            headerName.RefersTo = $"'{sheet.Name}'!$A$1:$E$1";

            // Apples data range
            int applesIdx = names.Add("ApplesData");
            Name applesName = names[applesIdx];
            applesName.RefersTo = $"'{sheet.Name}'!$A$2:$E$2";

            // Oranges data range
            int orangesIdx = names.Add("OrangesData");
            Name orangesName = names[orangesIdx];
            orangesName.RefersTo = $"'{sheet.Name}'!$A$3:$E$3";

            // -----------------------------------------------------------------
            // 3. Build a PDF bookmark hierarchy based on the named ranges.
            // -----------------------------------------------------------------
            PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
            {
                Text = null,               // Invisible root entry
                IsOpen = true,
                SubEntry = new ArrayList()
            };

            // Helper to add a bookmark entry for a given name and its start cell
            void AddBookmark(string name, Cell startCell)
            {
                PdfBookmarkEntry entry = new PdfBookmarkEntry
                {
                    Text = name,               // Visible title in the PDF bookmark pane.
                    Destination = startCell,   // Cell the bookmark points to.
                    IsOpen = true
                };
                entry.DestinationName = name + "_Dest";
                rootBookmark.SubEntry.Add(entry);
                Console.WriteLine($"Added bookmark for named range '{name}' pointing to {startCell.Name}.");
            }

            // Add bookmarks for the three named ranges we created
            AddBookmark("Header", sheet.Cells["A1"]);
            AddBookmark("ApplesData", sheet.Cells["A2"]);
            AddBookmark("OrangesData", sheet.Cells["A3"]);

            // -----------------------------------------------------------------
            // 4. Configure PDF save options with the constructed bookmark tree.
            // -----------------------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                Bookmark = rootBookmark
            };

            // -----------------------------------------------------------------
            // 5. Save the workbook as a PDF with bookmarks.
            // -----------------------------------------------------------------
            string outputPath = "WorkbookWithBookmarks.pdf";
            workbook.Save(outputPath, pdfOptions);
            Console.WriteLine($"PDF saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}