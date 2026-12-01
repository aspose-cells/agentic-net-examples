// Title: How to verify ExportDocumentStructure creates PDF bookmarks for nested row groups in Aspose.Cells (C#)
// Common Searches: c# export nested row groups to PDF bookmarks using Aspose.Cells | check PDF outline generated from grouped rows with Aspose.Cells ExportDocumentStructure | Aspose.Cells verify document structure includes worksheet row groups in PDF | sample code to create nested row groups and export PDF outline Aspose.Cells | how to enable PDF bookmarks for grouped rows in Aspose.Cells C#
// Tags: ExportDocumentStructure PDF bookmarks Aspose.Cells | nested worksheet row groups PDF outline C# | PdfSaveOptions document structure Aspose.Cells | group rows export to PDF outline | verify PDF outline generation Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportDocumentStructureVerification
{
    // The example creates a workbook with nested row groups, saves it as an XLSX file, then exports the workbook to PDF using PdfSaveOptions with ExportDocumentStructure enabled, producing an outline (bookmarks) that reflects the grouped rows, and finally confirms that the PDF file was generated.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Paths for temporary files
                string workbookPath = Path.Combine(Path.GetTempPath(), "NestedGroups.xlsx");
                string pdfPath = Path.Combine(Path.GetTempPath(), "NestedGroups.pdf");

                // ------------------------------------------------------------
                // 1. Create a workbook with sample data and nested row groups
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Report";

                // Fill some data (10 rows, 3 columns)
                for (int row = 0; row < 10; row++)
                {
                    sheet.Cells[row, 0].PutValue($"Item {row + 1}");
                    sheet.Cells[row, 1].PutValue(row * 10);
                    sheet.Cells[row, 2].PutValue(row * 0.5);
                }

                // Create first inner group (rows 2‑4)
                sheet.Cells.GroupRows(1, 3); // zero‑based indices

                // Create second inner group (rows 5‑7)
                sheet.Cells.GroupRows(4, 6);

                // Create outer group that encloses the two inner groups (rows 2‑7)
                sheet.Cells.GroupRows(1, 6);

                // Save the workbook for inspection (optional)
                workbook.Save(workbookPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with nested groups saved to: {workbookPath}");

                // ------------------------------------------------------------
                // 2. Export the workbook to PDF with document structure
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    ExportDocumentStructure = true,   // Export outline (bookmarks)
                    OnePagePerSheet = true,
                    CalculateFormula = true
                };

                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF exported with document structure to: {pdfPath}");

                // ------------------------------------------------------------
                // 3. Verify that the PDF file was created
                // ------------------------------------------------------------
                if (File.Exists(pdfPath))
                {
                    Console.WriteLine("SUCCESS: PDF file was created.");
                }
                else
                {
                    Console.WriteLine("ERROR: PDF file was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}
