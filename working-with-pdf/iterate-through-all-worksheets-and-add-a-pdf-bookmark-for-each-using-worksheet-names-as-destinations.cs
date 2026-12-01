// Title: Add PDF bookmarks for every worksheet using worksheet names as destinations with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells how to create PDF bookmarks for each worksheet | generate PDF with a bookmark for every Excel sheet using Aspose.Cells | set worksheet name as PDF bookmark destination in Aspose.Cells C# | Aspose.Cells PdfSaveOptions bookmark property example for multiple sheets | one page per sheet PDF export with bookmarks using Aspose.Cells
// Tags: add worksheet bookmarks to PDF Aspose.Cells | hierarchical PDF bookmarks via PdfSaveOptions C# | single sheet per PDF page setting Aspose.Cells | define PDF bookmark target cell Aspose.Cells | iterate worksheets create PDF bookmarks C#

using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

// The C# program loads (or creates) an Excel workbook, builds a root PdfBookmarkEntry named "Worksheets", iterates through each worksheet adding a PdfBookmarkEntry with the sheet name and cell A1 as the destination, attaches these entries to the root, configures PdfSaveOptions with the bookmark hierarchy and optional OnePagePerSheet, and saves the workbook as a PDF containing navigable bookmarks for every worksheet.
class Program
{
    static void Main(string[] args)
    {
        // Path to the source Excel file. Change as needed.
        string inputPath = "input.xlsx";
        // Path for the generated PDF file.
        string outputPath = "output.pdf";

        // Load the workbook. If the file does not exist, create a sample workbook.
        Workbook workbook;
        if (System.IO.File.Exists(inputPath))
        {
            workbook = new Workbook(inputPath);
        }
        else
        {
            workbook = CreateSampleWorkbook();
            workbook.Save(inputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Sample workbook created at '{inputPath}'.");
        }

        // Build the root bookmark entry.
        PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
        {
            Text = "Worksheets",
            IsOpen = true,
            SubEntry = new ArrayList()
        };

        // Iterate through all worksheets and create a bookmark for each.
        foreach (Worksheet sheet in workbook.Worksheets)
        {
            // Ensure the worksheet has at least one cell to act as a destination.
            // Using cell A1 as the destination point.
            Cell destinationCell = sheet.Cells["A1"];
            destinationCell.PutValue($"Start of sheet \"{sheet.Name}\"");

            PdfBookmarkEntry sheetBookmark = new PdfBookmarkEntry
            {
                Text = sheet.Name,
                Destination = destinationCell,
                IsOpen = true
            };

            // Add the sheet bookmark to the root's sub‑entries.
            rootBookmark.SubEntry.Add(sheetBookmark);
        }

        // Configure PDF save options with the constructed bookmark hierarchy.
        PdfSaveOptions pdfOptions = new PdfSaveOptions
        {
            // Assign the root bookmark entry.
            Bookmark = rootBookmark,
            // Optional: one page per sheet for clearer navigation.
            OnePagePerSheet = true
        };

        // Save the workbook as PDF with bookmarks.
        workbook.Save(outputPath, pdfOptions);
        Console.WriteLine($"PDF saved with bookmarks at '{outputPath}'.");
    }

    private static Workbook CreateSampleWorkbook()
    {
        Workbook wb = new Workbook();

        // First sheet (default) already exists.
        Worksheet ws1 = wb.Worksheets[0];
        ws1.Name = "Summary";
        ws1.Cells["A1"].PutValue("Summary Sheet");
        ws1.Cells["A2"].PutValue(DateTime.Now);

        // Add additional sheets.
        Worksheet ws2 = wb.Worksheets.Add("Data");
        ws2.Cells["A1"].PutValue("Data Sheet");
        ws2.Cells["A2"].PutValue(123);
        ws2.Cells["B2"].PutValue(456);

        Worksheet ws3 = wb.Worksheets.Add("Report");
        ws3.Cells["A1"].PutValue("Report Sheet");
        ws3.Cells["A2"].PutValue("Lorem ipsum dolor sit amet.");

        return wb;
    }
}
