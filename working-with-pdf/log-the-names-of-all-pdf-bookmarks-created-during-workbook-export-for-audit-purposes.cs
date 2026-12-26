using System;
using System.Collections;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PdfBookmarkAudit
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path to output PDF and audit log
                string pdfPath = "WorkbookWithBookmarks.pdf";
                string logPath = "bookmark_audit.log";

                // Create a new workbook and add sample data
                Workbook workbook = new Workbook();
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Summary";
                sheet1.Cells["A1"].PutValue("Summary Sheet");
                sheet1.Cells["A2"].PutValue("See details in the following sections.");

                // Add a second worksheet
                Worksheet sheet2 = workbook.Worksheets.Add("Details");
                sheet2.Cells["A1"].PutValue("Details Sheet");
                sheet2.Cells["A2"].PutValue("Item");
                sheet2.Cells["B2"].PutValue("Quantity");
                sheet2.Cells["A3"].PutValue("Apples");
                sheet2.Cells["B3"].PutValue(10);
                sheet2.Cells["A4"].PutValue("Oranges");
                sheet2.Cells["B4"].PutValue(20);

                // Build PDF bookmark hierarchy
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Workbook Root",
                    Destination = sheet1.Cells["A1"],
                    IsOpen = true,
                    SubEntry = new ArrayList()
                };

                PdfBookmarkEntry summaryBookmark = new PdfBookmarkEntry
                {
                    Text = "Summary Section",
                    Destination = sheet1.Cells["A1"],
                    IsOpen = true
                };

                PdfBookmarkEntry detailsBookmark = new PdfBookmarkEntry
                {
                    Text = "Details Section",
                    Destination = sheet2.Cells["A1"],
                    IsOpen = true,
                    SubEntry = new ArrayList()
                };

                PdfBookmarkEntry applesBookmark = new PdfBookmarkEntry
                {
                    Text = "Apples",
                    Destination = sheet2.Cells["A3"]
                };

                PdfBookmarkEntry orangesBookmark = new PdfBookmarkEntry
                {
                    Text = "Oranges",
                    Destination = sheet2.Cells["A4"]
                };

                // Assemble hierarchy
                detailsBookmark.SubEntry.Add(applesBookmark);
                detailsBookmark.SubEntry.Add(orangesBookmark);
                rootBookmark.SubEntry.Add(summaryBookmark);
                rootBookmark.SubEntry.Add(detailsBookmark);

                // Prepare PDF save options with the bookmark structure
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    Bookmark = rootBookmark
                };

                // Log bookmark names to a file (and console) before saving
                using (StreamWriter logWriter = new StreamWriter(logPath, false))
                {
                    logWriter.WriteLine("PDF Bookmark Audit Log");
                    logWriter.WriteLine($"Generated on: {DateTime.Now}");
                    logWriter.WriteLine(new string('-', 40));

                    Console.WriteLine("Logging PDF bookmarks:");
                    LogBookmarkEntry(rootBookmark, logWriter, 0);
                }

                // Save the workbook as PDF
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved to '{pdfPath}'.");
                Console.WriteLine($"Bookmark audit written to '{logPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <summary>
        /// Recursively logs the Text of each PdfBookmarkEntry.
        /// </summary>
        /// <param name="entry">Current bookmark entry.</param>
        /// <param name="writer">Writer to output the log.</param>
        /// <param name="level">Depth level for indentation.</param>
        private static void LogBookmarkEntry(PdfBookmarkEntry entry, StreamWriter writer, int level)
        {
            if (entry == null) return;

            string indent = new string(' ', level * 2);
            string text = string.IsNullOrEmpty(entry.Text) ? "(no title)" : entry.Text;

            writer.WriteLine($"{indent}- {text}");
            Console.WriteLine($"{indent}- {text}");

            // SubEntry is an ArrayList of child PdfBookmarkEntry objects
            if (entry.SubEntry != null)
            {
                foreach (object obj in entry.SubEntry)
                {
                    if (obj is PdfBookmarkEntry childEntry)
                    {
                        LogBookmarkEntry(childEntry, writer, level + 1);
                    }
                }
            }
        }
    }
}