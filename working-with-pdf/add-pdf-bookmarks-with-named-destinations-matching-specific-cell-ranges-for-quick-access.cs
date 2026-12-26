using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        // -----------------------------------------------------------------
        // Prepare a workbook – load if it exists, otherwise create a sample.
        // -----------------------------------------------------------------
        const string excelPath = "input.xlsx";
        Workbook workbook;

        if (System.IO.File.Exists(excelPath))
        {
            workbook = new Workbook(excelPath);
            Console.WriteLine($"Loaded existing workbook: {excelPath}");
        }
        else
        {
            workbook = new Workbook();
            Worksheet ws = workbook.Worksheets[0];
            ws.Name = "Data";

            // Sample data for three sections
            ws.Cells["A1"].PutValue("Section 1");
            ws.Cells["A2"].PutValue("Details for section 1");
            ws.Cells["B5"].PutValue("Section 2");
            ws.Cells["B6"].PutValue("Details for section 2");
            ws.Cells["C10"].PutValue("Section 3");
            ws.Cells["C11"].PutValue("Details for section 3");

            workbook.Save(excelPath);
            Console.WriteLine($"Created sample workbook: {excelPath}");
        }

        // --------------------------------------------------------------
        // Build PDF bookmark hierarchy with named destinations (ranges)
        // --------------------------------------------------------------
        Worksheet sheet = workbook.Worksheets[0];

        // Root bookmark – acts as a container for all sections
        PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
        {
            Text = "Document Outline",
            IsOpen = true,
            SubEntry = new ArrayList()
        };

        // Helper method to create a bookmark entry for a specific cell range
        PdfBookmarkEntry CreateBookmark(string title, string cellReference, string destinationName, bool isOpen = false)
        {
            return new PdfBookmarkEntry
            {
                Text = title,
                Destination = sheet.Cells[cellReference],
                DestinationName = destinationName,
                IsOpen = isOpen
            };
        }

        // Define bookmarks for the three sections
        PdfBookmarkEntry sec1 = CreateBookmark("Section 1", "A1", "Sec1Dest", true);
        PdfBookmarkEntry sec2 = CreateBookmark("Section 2", "B5", "Sec2Dest");
        PdfBookmarkEntry sec3 = CreateBookmark("Section 3", "C10", "Sec3Dest");

        // Assemble hierarchy
        rootBookmark.SubEntry.Add(sec1);
        rootBookmark.SubEntry.Add(sec2);
        rootBookmark.SubEntry.Add(sec3);

        // --------------------------------------------------------------
        // Configure PDF save options with the bookmark structure
        // --------------------------------------------------------------
        PdfSaveOptions pdfOptions = new PdfSaveOptions
        {
            Bookmark = rootBookmark,
            OnePagePerSheet = false // optional: keep sheets on the same page when possible
        };

        const string pdfPath = "output.pdf";
        try
        {
            workbook.Save(pdfPath, pdfOptions);
            Console.WriteLine($"PDF successfully saved to '{pdfPath}' with bookmarks.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error saving PDF: {ex.Message}");
        }
    }
}