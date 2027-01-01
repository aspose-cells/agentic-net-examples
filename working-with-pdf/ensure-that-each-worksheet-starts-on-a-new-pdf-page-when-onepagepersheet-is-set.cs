using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsOnePagePerSheetDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // -------------------------------------------------
                // Worksheet 1 – fill with enough rows to span
                // multiple pages if OnePagePerSheet were false
                // -------------------------------------------------
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "FirstSheet";
                for (int row = 0; row < 200; row++)
                {
                    sheet1.Cells[row, 0].PutValue($"Row {row + 1} - Column A");
                    sheet1.Cells[row, 1].PutValue($"Row {row + 1} - Column B");
                    sheet1.Cells[row, 2].PutValue($"Row {row + 1} - Column C");
                }

                // -------------------------------------------------
                // Worksheet 2 – another set of data
                // -------------------------------------------------
                Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");
                for (int row = 0; row < 150; row++)
                {
                    sheet2.Cells[row, 0].PutValue($"Item {row + 1}");
                    sheet2.Cells[row, 1].PutValue(row * 10);
                }

                // -------------------------------------------------
                // Worksheet 3 – a small sheet to demonstrate
                // that even a single‑page sheet starts on a new page
                // -------------------------------------------------
                Worksheet sheet3 = workbook.Worksheets.Add("ThirdSheet");
                sheet3.Cells["A1"].PutValue("Summary");
                sheet3.Cells["A2"].PutValue("Total:");
                sheet3.Cells["B2"].Formula = "=SUM('SecondSheet'!B1:B150)";

                // Calculate formulas so that the result appears in the PDF
                workbook.CalculateFormula();

                // -------------------------------------------------
                // Configure PDF save options
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensures each worksheet is rendered on a single PDF page.
                    // When combined with the default SheetSet (All visible sheets),
                    // each worksheet will start on a new page.
                    OnePagePerSheet = true,

                    // Explicitly set the sheet set to all sheets (optional, but clear).
                    SheetSet = SheetSet.All,

                    // Optional: set compliance or other options as needed.
                    // Compliance = PdfCompliance.PdfA1b,
                };

                // Save the workbook as PDF
                string outputPath = "WorksheetsOnePagePerSheet.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
                Console.WriteLine("Each worksheet starts on a new page because OnePagePerSheet is enabled.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}