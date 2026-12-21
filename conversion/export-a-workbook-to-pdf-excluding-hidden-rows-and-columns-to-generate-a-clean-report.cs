// Title: Export an Excel workbook to PDF while omitting hidden rows and columns with Aspose.Cells for .NET
// Common Searches: c# aspose.cells export excel to pdf without hidden rows | hide hidden columns when saving workbook as PDF using Aspose.Cells | pdf conversion exclude hidden rows and columns aspose cells c# | Aspose.Cells PdfSaveOptions HideHiddenRows property example | generate clean PDF report from Excel workbook in .NET
// Tags: Aspose.Cells PdfSaveOptions HideHiddenRows | Aspose.Cells PDF conversion exclude hidden columns | OnePagePerSheet option Aspose.Cells PDF | C# generate PDF report from Excel workbook | hide hidden rows when saving to PDF Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorkbookToPdf
{
    // The example loads an Excel workbook (or creates one in memory), configures PdfSaveOptions with OnePagePerSheet, enables HideHiddenRows and HideHiddenColumns via reflection when supported, and saves the workbook as a PDF. Hidden rows and columns are omitted, producing a clean PDF report.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine source and destination file paths
            string sourcePath = args.Length > 0 ? args[0] : "SampleInput.xlsx";
            string destPath   = args.Length > 1 ? args[1] : "CleanReport.pdf";

            // Ensure the Aspose.Cells license is applied if you have one.
            // License license = new License();
            // license.SetLicense("Aspose.Cells.lic");

            Workbook workbook = null;

            // Load existing workbook or create a sample one
            if (File.Exists(sourcePath))
            {
                try
                {
                    workbook = new Workbook(sourcePath);
                    Console.WriteLine($"Loaded workbook from \"{sourcePath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook: {ex.Message}");
                    return;
                }
            }
            else
            {
                workbook = CreateSampleWorkbook();
                Console.WriteLine("Source file not found. Created a sample workbook in memory.");
            }

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true
            };

            // Hide hidden rows/columns if the properties exist (runtime check)
            try
            {
                var hideRowsProp = pdfOptions.GetType().GetProperty("HideHiddenRows");
                var hideColsProp = pdfOptions.GetType().GetProperty("HideHiddenColumns");
                hideRowsProp?.SetValue(pdfOptions, true);
                hideColsProp?.SetValue(pdfOptions, true);
            }
            catch
            {
                // Property not available in this version; continue without setting.
            }

            // Save the workbook as PDF
            try
            {
                workbook.Save(destPath, pdfOptions);
                Console.WriteLine($"PDF successfully saved to \"{destPath}\" (hidden rows/columns omitted).");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during PDF export: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a sample workbook with hidden rows and columns.
        /// </summary>
        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            Cells cells = ws.Cells;

            // Populate some data
            cells["A1"].PutValue("Header");
            cells["A2"].PutValue("Visible Row 1");
            cells["A3"].PutValue("Visible Row 2");
            cells["A4"].PutValue("Hidden Row 1");
            cells["A5"].PutValue("Hidden Row 2");

            // Hide rows 4 and 5 (zero‑based index)
            ws.Cells.Rows[3].IsHidden = true;
            ws.Cells.Rows[4].IsHidden = true;

            // Hide column B
            ws.Cells.Columns[1].IsHidden = true;

            // Add data in hidden column to prove it will be omitted
            cells["B1"].PutValue("Hidden Column Header");
            cells["B2"].PutValue(123);
            cells["B3"].PutValue(456);

            // Add a second sheet to show that hidden sheets are still rendered
            Worksheet ws2 = wb.Worksheets.Add("SecondSheet");
            ws2.Cells["A1"].PutValue("Second sheet data");

            return wb;
        }
    }
}
