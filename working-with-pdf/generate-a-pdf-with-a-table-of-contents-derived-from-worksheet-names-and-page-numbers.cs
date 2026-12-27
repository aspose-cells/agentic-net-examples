using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

class Program
{
    static void Main()
    {
        const string outputPdf = "WorkbookWithTOC.pdf";

        try
        {
            // -------------------------------------------------
            // 1. Create a workbook with several worksheets
            // -------------------------------------------------
            Workbook workbook = new Workbook();

            // The first worksheet already exists in the workbook
            Worksheet sheet0 = workbook.Worksheets[0];
            sheet0.Name = "Chapter 1";

            // Add additional worksheets
            for (int i = 2; i <= 4; i++)
            {
                Worksheet ws = workbook.Worksheets.Add($"Chapter {i}");
                ws.Name = $"Chapter {i}";
            }

            // Populate each sheet with enough rows to generate more than one page
            foreach (Worksheet ws in workbook.Worksheets)
            {
                for (int row = 0; row < 150; row++)
                {
                    ws.Cells[row, 0].PutValue($"{ws.Name} - Row {row + 1}");
                }
            }

            // -------------------------------------------------
            // 2. Calculate start page numbers for each worksheet
            // -------------------------------------------------
            var sheetStartPages = new List<(string Name, int StartPage)>();
            int cumulativePage = 1; // PDF pages are 1‑based

            foreach (Worksheet ws in workbook.Worksheets)
            {
                try
                {
                    // Render the sheet to determine how many pages it occupies
                    ImageOrPrintOptions printOptions = new ImageOrPrintOptions
                    {
                        OnePagePerSheet = false,               // allow multiple pages per sheet
                        ImageType = ImageType.Png               // format is irrelevant; we only need page count
                    };

                    SheetRender sheetRender = new SheetRender(ws, printOptions);
                    int sheetPageCount = sheetRender.PageCount;

                    sheetStartPages.Add((ws.Name, cumulativePage));
                    cumulativePage += sheetPageCount;
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing sheet '{ws.Name}': {ex.Message}");
                    // Still record the start page to keep TOC consistent
                    sheetStartPages.Add((ws.Name, cumulativePage));
                }
            }

            // -------------------------------------------------
            // 3. Insert a Table of Contents worksheet at the beginning
            // -------------------------------------------------
            Worksheet tocSheet = workbook.Worksheets.Insert(0, SheetType.Worksheet);
            tocSheet.Name = "Table of Contents";

            // Header
            tocSheet.Cells[0, 0].PutValue("Table of Contents");
            var headerStyle = tocSheet.Cells[0, 0].GetStyle();
            headerStyle.Font.IsBold = true;
            tocSheet.Cells[0, 0].SetStyle(headerStyle);

            // Populate TOC entries
            for (int i = 0; i < sheetStartPages.Count; i++)
            {
                var entry = sheetStartPages[i];
                int row = i + 2; // start from row 2 (zero‑based index)
                tocSheet.Cells[row, 0].PutValue(entry.Name);
                tocSheet.Cells[row, 1].PutValue(entry.StartPage);
            }

            // -------------------------------------------------
            // 4. Save the workbook as PDF
            // -------------------------------------------------
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = false // allow sheets to span multiple pages
            };

            // Ensure the output directory exists
            string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdf));
            if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
            {
                Directory.CreateDirectory(outputDir);
            }

            workbook.Save(outputPdf, pdfOptions);
            Console.WriteLine($"PDF successfully created: {outputPdf}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unexpected error: {ex.Message}");
        }
    }
}