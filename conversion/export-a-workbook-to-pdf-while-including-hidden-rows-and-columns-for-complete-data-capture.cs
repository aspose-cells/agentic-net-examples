// Title: Convert an Excel workbook to PDF with Aspose.Cells for .NET while including hidden rows, columns and hidden sheets
// Common Searches: Aspose.Cells C# export Excel to PDF include hidden rows and columns | How to save hidden worksheets as PDF using Aspose.Cells .NET | PdfSaveOptions SheetSet.All to render hidden data in PDF | C# generate PDF from Excel that contains hidden rows | Include hidden columns in PDF conversion with Aspose.Cells | Export hidden sheet to PDF Aspose.Cells example
// Tags: Aspose.Cells hidden rows PDF export | hidden columns PDF conversion Aspose.Cells | export hidden worksheets to PDF .NET | PdfSaveOptions SheetSet.All example | Excel to PDF preserving hidden data Aspose

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorkbookToPdfWithHiddenData
{
    // The sample loads an Excel workbook (or creates one with hidden rows, hidden columns, and a hidden sheet), configures PdfSaveOptions with SheetSet.All to ensure all hidden elements are rendered, and saves the workbook as a PDF using Aspose.Cells for .NET, resulting in a PDF that contains the previously hidden data.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input Excel and output PDF.
            string inputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.xlsx");
            string outputPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "output.pdf");

            try
            {
                // Ensure a license is set if you have one.
                // var license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Create a sample workbook if the input file is missing.
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbookWithHiddenElements(inputPath);
                    Console.WriteLine($"Sample workbook created at: {inputPath}");
                }

                // Load the workbook (input file is guaranteed to exist now).
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options to include hidden rows/columns and hidden sheets.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    SheetSet = SheetSet.All // Include all sheets (visible and hidden).
                };

                // Ensure the output directory exists.
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook as PDF.
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully exported to PDF: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while exporting the workbook to PDF:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Full path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithHiddenElements(string filePath)
        {
            try
            {
                Workbook wb = new Workbook();

                // -------------------------------------------------
                // Worksheet 1 – contains hidden rows and columns.
                // -------------------------------------------------
                Worksheet ws1 = wb.Worksheets[0];
                ws1.Name = "VisibleSheet";

                // Populate visible data.
                ws1.Cells["A1"].PutValue("Visible Row 1, Column A");
                ws1.Cells["B1"].PutValue("Visible Row 1, Column B");
                ws1.Cells["A2"].PutValue("Visible Row 2, Column A");
                ws1.Cells["B2"].PutValue("Visible Row 2, Column B");

                // Hide row 4 (zero‑based index 3) and add data.
                ws1.Cells.Rows[3].IsHidden = true;
                ws1.Cells["A4"].PutValue("Hidden Row 4, Column A");
                ws1.Cells["B4"].PutValue("Hidden Row 4, Column B");

                // Hide column C (zero‑based index 2) and add data.
                ws1.Cells.Columns[2].IsHidden = true;
                ws1.Cells["C1"].PutValue("Hidden Column C, Row 1");
                ws1.Cells["C2"].PutValue("Hidden Column C, Row 2");
                ws1.Cells["C4"].PutValue("Hidden Column C, Row 4");

                // -------------------------------------------------
                // Worksheet 2 – hidden sheet.
                // -------------------------------------------------
                Worksheet ws2 = wb.Worksheets.Add("HiddenSheet");
                ws2.IsVisible = false; // Hide the entire sheet.
                ws2.Cells["A1"].PutValue("Data on a hidden sheet");

                // Save the workbook.
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("Failed to create sample workbook:");
                Console.Error.WriteLine(ex.Message);
                throw;
            }
        }
    }
}
