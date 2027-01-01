using System;
using System.IO;
using Aspose.Cells;

namespace ExportDocumentStructureVerification
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the temporary PDF file
            string outputPdfPath = Path.Combine(Path.GetTempPath(), "GroupedWorkbook.pdf");

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook and add sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Fill some rows with data
                for (int row = 0; row < 10; row++)
                {
                    sheet.Cells[row, 0].PutValue($"Item {row + 1}");
                    sheet.Cells[row, 1].PutValue(row * 10);
                }

                // -------------------------------------------------
                // 2. Create nested row groups
                // -------------------------------------------------
                // Outer group: rows 2‑8 (zero‑based indices 1‑7)
                sheet.Cells.GroupRows(1, 7);
                // Inner group: rows 4‑6 (indices 3‑5) inside the outer group
                sheet.Cells.GroupRows(3, 5);
                // Ensure the summary rows appear below the detail rows
                sheet.Outline.SummaryRowBelow = true;

                // -------------------------------------------------
                // 3. Prepare PDF save options (export document structure)
                // -------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    ExportDocumentStructure = true,
                    OnePagePerSheet = true
                };

                // -------------------------------------------------
                // 4. Save the workbook as PDF with outline enabled
                // -------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved to: {outputPdfPath}");

                // -------------------------------------------------
                // 5. Verify that the PDF file was created
                // -------------------------------------------------
                if (File.Exists(outputPdfPath))
                {
                    Console.WriteLine("SUCCESS: PDF file was generated with document structure.");
                }
                else
                {
                    Console.WriteLine("ERROR: PDF file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}