// Title: C# example: group columns, auto‑fit rows, and export a worksheet to PDF with Aspose.Cells
// Common Searches: C# how to group columns B to D using Aspose.Cells | Aspose.Cells auto‑fit rows after column grouping in .NET | Export a worksheet with column outlines to PDF using Aspose.Cells C# | Set OnePagePerSheet and PDF/A‑1b options when saving PDF with Aspose.Cells | Aspose.Cells sample code for column grouping and PDF export
// Tags: group columns Aspose.Cells | auto-fit rows Aspose.Cells | export worksheet PDF Aspose.Cells | PdfSaveOptions OnePagePerSheet | PDF/A-1b compliance Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsColumnGroupingPdfExport
{
    // Demonstrates creating a workbook, populating data, grouping columns B‑D, auto‑fitting all rows, and saving the worksheet as a PDF with OnePagePerSheet and PDF/A‑1b compliance using Aspose.Cells for .NET.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "DataSheet";

                // -----------------------------------------------------------------
                // 2. Populate sample data across several columns
                // -----------------------------------------------------------------
                // Header row
                worksheet.Cells["A1"].PutValue("ID");
                worksheet.Cells["B1"].PutValue("First Name");
                worksheet.Cells["C1"].PutValue("Last Name");
                worksheet.Cells["D1"].PutValue("Email");
                worksheet.Cells["E1"].PutValue("Phone");

                // Sample rows
                for (int i = 0; i < 20; i++)
                {
                    int row = i + 2; // Data starts from row 2
                    worksheet.Cells[row, 0].PutValue(i + 1); // ID
                    worksheet.Cells[row, 1].PutValue($"First{i + 1}");
                    worksheet.Cells[row, 2].PutValue($"Last{i + 1}");
                    worksheet.Cells[row, 3].PutValue($"user{i + 1}@example.com");
                    worksheet.Cells[row, 4].PutValue($"555-010{i:D2}");
                }

                // -----------------------------------------------------------------
                // 3. Group columns B (index 1) through D (index 3)
                // -----------------------------------------------------------------
                // Cells.GroupColumns uses zero‑based column indexes.
                worksheet.Cells.GroupColumns(1, 3);

                // Optional: set the outline level for the grouped columns (default is 1)
                // worksheet.Cells.GroupColumns(1, 3, 1, false);

                // -----------------------------------------------------------------
                // 4. Auto‑fit all rows so that row heights adjust to the content
                //    within the grouped columns.
                // -----------------------------------------------------------------
                // AutoFitRows adjusts every row in the worksheet.
                worksheet.AutoFitRows();

                // -----------------------------------------------------------------
                // 5. Export the worksheet to PDF
                // -----------------------------------------------------------------
                // You can customize PDF options if needed.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: one page per sheet (optional)
                    OnePagePerSheet = true,
                    // Example: set compliance to PDF/A‑1b (optional)
                    Compliance = PdfCompliance.PdfA1b
                };

                string outputPdfPath = "GroupedColumnsExport.pdf";

                // Save the workbook as PDF using the options defined above.
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"Workbook successfully saved as PDF to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
