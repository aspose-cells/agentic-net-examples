using System;
using System.Collections;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportDocumentStructureWithBookmarks
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the output PDF
            string outputPdfPath = "DocumentStructureWithBookmarks.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();

                // Add three worksheets
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Summary";
                Worksheet sheet2 = workbook.Worksheets.Add("Details");
                Worksheet sheet3 = workbook.Worksheets.Add("Appendix");

                // Fill some cells in each sheet
                sheet1.Cells["A1"].PutValue("Summary Section");
                sheet1.Cells["A2"].PutValue("This is the summary of the report.");

                sheet2.Cells["A1"].PutValue("Details Section");
                sheet2.Cells["A2"].PutValue("Detailed data goes here.");

                sheet3.Cells["A1"].PutValue("Appendix Section");
                sheet3.Cells["A2"].PutValue("Additional information.");

                // ------------------------------------------------------------
                // 2. Build PDF bookmark hierarchy
                // ------------------------------------------------------------
                // Root bookmark (will appear as the top level entry in PDF outline)
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Report",
                    Destination = sheet1.Cells["A1"],
                    IsOpen = true,
                    SubEntry = new ArrayList()
                };

                // Sub‑bookmark for Summary sheet
                PdfBookmarkEntry summaryBookmark = new PdfBookmarkEntry
                {
                    Text = "Summary",
                    Destination = sheet1.Cells["A1"],
                    IsOpen = true
                };

                // Sub‑bookmark for Details sheet
                PdfBookmarkEntry detailsBookmark = new PdfBookmarkEntry
                {
                    Text = "Details",
                    Destination = sheet2.Cells["A1"],
                    IsOpen = false
                };

                // Sub‑bookmark for Appendix sheet
                PdfBookmarkEntry appendixBookmark = new PdfBookmarkEntry
                {
                    Text = "Appendix",
                    Destination = sheet3.Cells["A1"],
                    IsOpen = false
                };

                // Assemble hierarchy
                rootBookmark.SubEntry.Add(summaryBookmark);
                rootBookmark.SubEntry.Add(detailsBookmark);
                rootBookmark.SubEntry.Add(appendixBookmark);

                // ------------------------------------------------------------
                // 3. Configure PDF save options
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Attach the bookmark hierarchy
                    Bookmark = rootBookmark,

                    // Export document structure (outline) if the property exists.
                    // The property is available in newer versions; use reflection to avoid compile‑time errors.
                };

                // Attempt to set ExportDocumentStructure via reflection (safe for all versions)
                var exportDocStructProp = typeof(PdfSaveOptions).GetProperty("ExportDocumentStructure");
                if (exportDocStructProp != null && exportDocStructProp.CanWrite)
                {
                    exportDocStructProp.SetValue(pdfOptions, true);
                }

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                // ------------------------------------------------------------
                // 5. Verify that the file was created and report success
                // ------------------------------------------------------------
                if (File.Exists(outputPdfPath))
                {
                    Console.WriteLine($"PDF successfully created at: {Path.GetFullPath(outputPdfPath)}");
                    Console.WriteLine("The PDF contains a bookmark outline (document structure).");
                    Console.WriteLine("Open the PDF in any viewer and expand the bookmark pane to see the hierarchy.");
                }
                else
                {
                    Console.WriteLine("Error: PDF file was not created.");
                }
            }
            catch (Exception ex)
            {
                // Output any unexpected errors – do not hide failures
                Console.WriteLine("An exception occurred while exporting the document structure with bookmarks:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}