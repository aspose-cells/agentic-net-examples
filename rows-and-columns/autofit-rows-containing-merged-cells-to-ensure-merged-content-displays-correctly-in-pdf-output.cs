// Title: Auto‑fit rows that contain merged cells to keep wrapped text visible in PDF output with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# auto fit row height for merged cells before saving as PDF | How to ensure wrapped text in merged cells is displayed correctly in PDF using Aspose.Cells | C# code example for AutoFitRow on merged cell areas in Aspose.Cells | Adjust row height of vertically merged cells in Aspose.Cells when exporting to PDF | AutoFitRow method with merged cell range Aspose.Cells .NET tutorial
// Tags: AutoFitRow merged cell range Aspose.Cells | merged cells row height PDF export C# | wrap text merged cells Aspose.Cells | process merged areas AutoFitRow .NET | Aspose.Cells PDF export row height adjustment | auto fit rows with merged cells example

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AutoFitMergedRowsPdf
{
    // The sample creates a workbook, merges cells horizontally (A2:D2) and vertically (A4:A6), enables text wrapping, then iterates each merged area calling sheet.AutoFitRow for the exact merged rectangle. It also auto‑fits all rows containing data before saving the worksheet as a PDF with PdfSaveOptions, ensuring wrapped text in merged cells is fully visible in the generated PDF.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // -------------------------------------------------
                // 1. Create merged cells with long wrapped text
                // -------------------------------------------------

                // Horizontal merge: A2:D2 (row index 1, columns 0‑3)
                sheet.Cells.Merge(1, 0, 1, 3);
                sheet.Cells[1, 0].PutValue(
                    "This is a very long text that should wrap and require the row height to increase when auto‑fitted. " +
                    "It spans across merged cells A2:D2.");

                // Vertical merge: A4:A6 (rows 3‑5, column 0)
                sheet.Cells.Merge(3, 0, 2, 0);
                sheet.Cells[3, 0].PutValue(
                    "Vertical merged cell with a long text that needs the row height to be adjusted accordingly. " +
                    "It spans rows 4 to 6.");

                // Enable text wrapping for the merged cells
                Style wrapStyle = workbook.CreateStyle();
                wrapStyle.IsTextWrapped = true;
                StyleFlag wrapFlag = new StyleFlag { WrapText = true };
                sheet.Cells[1, 0].SetStyle(wrapStyle, wrapFlag);
                sheet.Cells[3, 0].SetStyle(wrapStyle, wrapFlag);

                // -------------------------------------------------
                // 2. Auto‑fit rows that contain merged cells
                // -------------------------------------------------
                AutoFitRowsWithMergedCells(sheet);

                // -------------------------------------------------
                // 3. Save the workbook as PDF
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                string outputPath = "MergedRowsAutoFit.pdf";
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }

        /// <param name="sheet">Worksheet to process.</param>
        static void AutoFitRowsWithMergedCells(Worksheet sheet)
        {
            try
            {
                // Process each merged cell area using the recommended API
                foreach (CellArea area in sheet.Cells.GetMergedAreas())
                {
                    // AutoFit rows for the exact rectangle that contains the merged area
                    // Signature: AutoFitRow(int startRow, int endRow, int startColumn, int endColumn)
                    sheet.AutoFitRow(area.StartRow, area.EndRow, area.StartColumn, area.EndColumn);
                }

                // Ensure any other rows with wrapped text are also fitted
                int maxRow = sheet.Cells.MaxDataRow;
                int maxCol = sheet.Cells.MaxDataColumn;
                if (maxRow >= 0 && maxCol >= 0)
                {
                    sheet.AutoFitRow(0, maxRow, 0, maxCol);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("AutoFitRowsWithMergedCells error: " + ex.Message);
            }
        }
    }
}
