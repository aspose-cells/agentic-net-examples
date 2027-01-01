using System;
using System.Collections;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportDocumentStructureDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();

                // First worksheet (default worksheet at index 0)
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Summary";

                sheet1.Cells["A1"].PutValue("Company Annual Report");
                sheet1.Cells["A3"].PutValue("Financial Overview");
                sheet1.Cells["A5"].PutValue("Operations Overview");

                // Add a second worksheet and obtain its reference
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Financials";
                sheet2.Cells["A1"].PutValue("Quarter");
                sheet2.Cells["B1"].PutValue("Revenue");
                sheet2.Cells["A2"].PutValue("Q1");
                sheet2.Cells["B2"].PutValue(125000);
                sheet2.Cells["A3"].PutValue("Q2");
                sheet2.Cells["B3"].PutValue(147500);
                sheet2.Cells["A4"].PutValue("Q3");
                sheet2.Cells["B4"].PutValue(160000);
                sheet2.Cells["A5"].PutValue("Q4");
                sheet2.Cells["B5"].PutValue(180000);

                // Add a third worksheet and obtain its reference
                int sheet3Index = workbook.Worksheets.Add();
                Worksheet sheet3 = workbook.Worksheets[sheet3Index];
                sheet3.Name = "Operations";
                sheet3.Cells["A1"].PutValue("Region");
                sheet3.Cells["B1"].PutValue("Units Produced");
                sheet3.Cells["A2"].PutValue("North");
                sheet3.Cells["B2"].PutValue(5000);
                sheet3.Cells["A3"].PutValue("South");
                sheet3.Cells["B3"].PutValue(4200);
                sheet3.Cells["A4"].PutValue("East");
                sheet3.Cells["B4"].PutValue(6100);
                sheet3.Cells["A5"].PutValue("West");
                sheet3.Cells["B5"].PutValue(5300);

                // -----------------------------------------------------------------
                // 2. Build PDF bookmark hierarchy.
                // -----------------------------------------------------------------
                // Root bookmark (top level entry in PDF outline)
                PdfBookmarkEntry rootBookmark = new PdfBookmarkEntry
                {
                    Text = "Annual Report",
                    Destination = sheet1.Cells["A1"], // Link to the title cell
                    IsOpen = true,
                    SubEntry = new ArrayList()
                };

                // First child: Financial Overview (links to sheet1 cell A3)
                PdfBookmarkEntry financialBookmark = new PdfBookmarkEntry
                {
                    Text = "Financial Overview",
                    Destination = sheet1.Cells["A3"],
                    IsOpen = false
                };

                // Sub‑bookmarks under Financial Overview linking to the Financials sheet
                PdfBookmarkEntry q1Bookmark = new PdfBookmarkEntry
                {
                    Text = "Q1",
                    Destination = sheet2.Cells["A2"]
                };
                PdfBookmarkEntry q2Bookmark = new PdfBookmarkEntry
                {
                    Text = "Q2",
                    Destination = sheet2.Cells["A3"]
                };
                PdfBookmarkEntry q3Bookmark = new PdfBookmarkEntry
                {
                    Text = "Q3",
                    Destination = sheet2.Cells["A4"]
                };
                PdfBookmarkEntry q4Bookmark = new PdfBookmarkEntry
                {
                    Text = "Q4",
                    Destination = sheet2.Cells["A5"]
                };

                // Assemble financial sub‑entries
                financialBookmark.SubEntry = new ArrayList { q1Bookmark, q2Bookmark, q3Bookmark, q4Bookmark };

                // Second child: Operations Overview (links to sheet1 cell A5)
                PdfBookmarkEntry operationsBookmark = new PdfBookmarkEntry
                {
                    Text = "Operations Overview",
                    Destination = sheet1.Cells["A5"],
                    IsOpen = false,
                    SubEntry = new ArrayList()
                };

                // Sub‑bookmarks under Operations Overview linking to the Operations sheet
                PdfBookmarkEntry northBookmark = new PdfBookmarkEntry
                {
                    Text = "North Region",
                    Destination = sheet3.Cells["A2"]
                };
                PdfBookmarkEntry southBookmark = new PdfBookmarkEntry
                {
                    Text = "South Region",
                    Destination = sheet3.Cells["A3"]
                };
                PdfBookmarkEntry eastBookmark = new PdfBookmarkEntry
                {
                    Text = "East Region",
                    Destination = sheet3.Cells["A4"]
                };
                PdfBookmarkEntry westBookmark = new PdfBookmarkEntry
                {
                    Text = "West Region",
                    Destination = sheet3.Cells["A5"]
                };

                operationsBookmark.SubEntry = new ArrayList { northBookmark, southBookmark, eastBookmark, westBookmark };

                // Attach children to the root bookmark
                rootBookmark.SubEntry.Add(financialBookmark);
                rootBookmark.SubEntry.Add(operationsBookmark);

                // -----------------------------------------------------------------
                // 3. Configure PDF save options.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Enable export of the document structure so that bookmarks become PDF outline entries.
                    ExportDocumentStructure = true,

                    // Assign the bookmark hierarchy we built.
                    Bookmark = rootBookmark,

                    // Optional: one page per worksheet for clearer navigation.
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF.
                // -----------------------------------------------------------------
                string outputPath = "AnnualReport.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully created at '{outputPath}'.");
                Console.WriteLine("Bookmarks have been exported as PDF outline entries.");
            }
            catch (Exception ex)
            {
                // Any exception is printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}