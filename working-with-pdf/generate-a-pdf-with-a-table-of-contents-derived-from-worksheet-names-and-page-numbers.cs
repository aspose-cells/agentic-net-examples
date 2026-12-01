// Title: Generate a PDF with a Table of Contents that lists worksheet names and page numbers using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export workbook to PDF with a separate Table of Contents sheet showing sheet names and page numbers | How to add a Table of Contents worksheet before saving Excel as PDF with OnePagePerSheet option in Aspose.Cells | C# code to create PDF from Excel where each worksheet starts on a new page and includes a TOC | Aspose.Cells generate PDF with automatic page numbers for each worksheet | Insert TOC sheet at index 0 and populate with worksheet names using Aspose.Cells .NET
// Tags: Aspose.Cells PDF export with table of contents | OnePagePerSheet option for PDF generation | Programmatic insertion of TOC worksheet | Filling TOC rows with sheet names and page numbers | C# workbook to PDF conversion with page numbering

using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfTocDemo
{
    // The example creates a workbook, adds sample worksheets, inserts a 'Table of Contents' sheet at the beginning, writes each worksheet's name and its corresponding page number (based on OnePagePerSheet), and saves the workbook as a PDF using Aspose.Cells PdfSaveOptions.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Path for the generated PDF
                string outputPdfPath = "WorkbookWithToc.pdf";

                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // 1. Create sample worksheets with some data
                // -------------------------------------------------
                // Worksheet 1
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "SalesData";
                PopulateSampleData(sheet1, "Sales", 1);

                // Worksheet 2
                Worksheet sheet2 = workbook.Worksheets.Add("Inventory");
                PopulateSampleData(sheet2, "Inventory", 2);

                // Worksheet 3
                Worksheet sheet3 = workbook.Worksheets.Add("Employees");
                PopulateSampleData(sheet3, "Employees", 3);

                // -------------------------------------------------
                // 2. Insert a Table of Contents sheet as the first sheet
                // -------------------------------------------------
                // Insert a blank worksheet at index 0
                Worksheet tocSheet = workbook.Worksheets.Insert(0, SheetType.Worksheet);
                tocSheet.Name = "Table of Contents";

                // Create a bold style for header cells
                Style headerStyle = workbook.CreateStyle();
                headerStyle.Font.IsBold = true;

                // Header row
                tocSheet.Cells["A1"].PutValue("Worksheet");
                tocSheet.Cells["B1"].PutValue("Page");
                tocSheet.Cells["A1"].SetStyle(headerStyle);
                tocSheet.Cells["B1"].SetStyle(headerStyle);

                // -------------------------------------------------
                // 3. Prepare PDF save options
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure each worksheet starts on a new page
                    OnePagePerSheet = true
                };

                // -------------------------------------------------
                // 4. Fill TOC entries (page numbers are 1‑based)
                // -------------------------------------------------
                for (int i = 1; i < workbook.Worksheets.Count; i++) // start from 1 to skip TOC sheet itself
                {
                    Worksheet ws = workbook.Worksheets[i];
                    int pageNumber = i + 1; // because OnePagePerSheet = true

                    int tocRow = i + 1; // rows are 1‑based; row 2 corresponds to index 1
                    tocSheet.Cells[tocRow, 0].PutValue(ws.Name);
                    tocSheet.Cells[tocRow, 1].PutValue(pageNumber);
                }

                // -------------------------------------------------
                // 5. Save the workbook as PDF
                // -------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF generated successfully: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        private static void PopulateSampleData(Worksheet sheet, string prefix, int sheetIndex)
        {
            // Add a header
            sheet.Cells["A1"].PutValue($"{prefix} Report");
            Style headerStyle = sheet.Workbook.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.Font.Size = 16;
            sheet.Cells["A1"].SetStyle(headerStyle);

            // Fill 50 rows of sample data
            for (int row = 2; row <= 51; row++)
            {
                sheet.Cells[row, 0].PutValue($"{prefix} Item {row - 1}");
                sheet.Cells[row, 1].PutValue(row * 10 + sheetIndex);
                sheet.Cells[row, 2].PutValue(DateTime.Today.AddDays(row - 2).ToShortDateString());
            }

            // Auto‑fit columns for better appearance
            sheet.AutoFitColumns();
        }
    }
}
