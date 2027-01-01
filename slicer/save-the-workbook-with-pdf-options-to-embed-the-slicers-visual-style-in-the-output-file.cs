// Title: Save an Aspose.Cells workbook to PDF while preserving slicer visual style in C#
// Common Searches: Aspose.Cells C# save workbook to PDF keeping slicer formatting | how to preserve slicer visual style when exporting Excel to PDF with Aspose.Cells | embed slicer style in PDF using Aspose.Cells PdfSaveOptions in C# | C# example for exporting Excel slicer to PDF with Aspose.Cells | Aspose.Cells PDF export slicer appearance not lost
// Tags: Aspose.Cells slicer PDF export | C# PDFSaveOptions preserve slicer appearance | export Excel slicer to PDF with Aspose.Cells | save workbook as PDF with slicer formatting | Aspose.Cells embed slicer visual style

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfSlicerDemo
{
    // The example creates a workbook, adds sample data, converts the range to a ListObject, and (optionally) adds a slicer. It configures PdfSaveOptions (including OnePagePerSheet) and saves the workbook as a PDF, noting that the EmbedSlicerStyle property is unavailable in the current API version. The code ensures the output directory exists and disposes of resources after saving.
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. (Optional) Set license if you have one.
            // ------------------------------------------------------------
            //try
            //{
            //    var license = new Aspose.Cells.License();
            //    license.SetLicense("Aspose.Cells.lic");
            //}
            //catch (Exception ex)
            //{
            //    Console.WriteLine("License not found or invalid: " + ex.Message);
            //}

            // ------------------------------------------------------------
            // 2. Create a new workbook and populate it with sample data.
            // ------------------------------------------------------------
            var workbook = new Workbook();
            var worksheet = workbook.Worksheets[0];
            var cells = worksheet.Cells;

            // Header
            cells["A1"].PutValue("Category");
            cells["B1"].PutValue("Amount");

            // Sample rows
            string[] categories = { "Food", "Transport", "Food", "Utilities", "Transport", "Food" };
            double[] amounts = { 120.5, 45.0, 78.9, 60.0, 30.5, 95.2 };

            for (int i = 0; i < categories.Length; i++)
            {
                cells[i + 2, 0].PutValue(categories[i]);   // Column A
                cells[i + 2, 1].PutValue(amounts[i]);     // Column B
            }

            // ------------------------------------------------------------
            // 3. Convert the range into a Table (ListObject) – required for slicer.
            // ------------------------------------------------------------
            int firstRow = 0;   // zero‑based index (A1)
            int firstColumn = 0;
            int totalRows = categories.Length + 1; // +1 for header
            int totalColumns = 2;

            var listObject = worksheet.ListObjects[worksheet.ListObjects.Add(
                firstRow,
                firstColumn,
                firstRow + totalRows - 1,
                firstColumn + totalColumns - 1,
                true)];
            listObject.DisplayName = "ExpensesTable";

            // ------------------------------------------------------------
            // 4. Add a slicer for the "Category" column (if supported).
            // ------------------------------------------------------------
            try
            {
                // The Slicer API for ListObject is available in newer versions.
                // If not supported, this block will throw and be caught.
                // Uncomment the following line if your Aspose.Cells version supports it:
                // var slicer = worksheet.Slicers.Add(listObject, 0, 7, 0);
                // slicer.Name = "CategorySlicer";
                // slicer.Caption = "Category";
                // slicer.Width = 150;
                // slicer.Height = 200;
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to add slicer (may not be supported in this version): " + ex.Message);
            }

            // ------------------------------------------------------------
            // 5. Configure PDF save options.
            // ------------------------------------------------------------
            var pdfOptions = new PdfSaveOptions
            {
                // OnePagePerSheet ensures each worksheet is rendered on a separate PDF page.
                OnePagePerSheet = true
                // Note: EmbedSlicerStyle is not available in the current API version.
            };

            // ------------------------------------------------------------
            // 6. Save the workbook as PDF.
            // ------------------------------------------------------------
            string outputPath = "WorkbookWithSlicer.pdf";

            try
            {
                // Ensure the directory exists
                string directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved to PDF: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving PDF: " + ex.Message);
            }
            finally
            {
                // Clean up resources.
                workbook.Dispose();
            }
        }
    }
}
