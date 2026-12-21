// Title: Load an XLSX file with LoadOptions, set printer paper size to Letter, and export to PDF using Aspose.Cells for .NET
// Common Searches: how to change printer paper size to Letter when converting Excel to PDF with Aspose.Cells C# | using LoadOptions to open an XLSX workbook and set PaperSize before PDF export in Aspose.Cells | Aspose.Cells C# verify number of PDF pages after setting paper size to Letter | C# Aspose.Cells set workbook.Settings.PaperSize to PaperLetter for PDF output | load Excel file with LoadOptions and apply OnePagePerSheet PDF save option in Aspose.Cells
// Tags: LoadOptions XLSX loading Aspose.Cells | Workbook.Settings.PaperSize Letter | PdfSaveOptions OnePagePerSheet setting | Excel to PDF conversion with specific paper size | C# verify generated PDF file size

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPaperSizeDemo
{
    // The example creates a temporary XLSX workbook (if missing), loads it using LoadOptions, sets the workbook's printer paper size to Letter via Settings.PaperSize, saves the workbook as a PDF with OnePagePerSheet enabled, and then confirms that the resulting PDF file exists and is non‑empty.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string tempXlsxPath = Path.Combine(Path.GetTempPath(), "sample.xlsx");
            string outputPdfPath = Path.Combine(Path.GetTempPath(), "sample.pdf");

            try
            {
                // -----------------------------------------------------------------
                // 1. Create a simple workbook (if it does not already exist)
                // -----------------------------------------------------------------
                if (!File.Exists(tempXlsxPath))
                {
                    var wbCreate = new Workbook();
                    var ws = wbCreate.Worksheets[0];
                    ws.Name = "Data";

                    // Populate a few rows of data – enough to fit on a single page
                    ws.Cells["A1"].PutValue("Item");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(20);
                    ws.Cells["A4"].PutValue("Cherry");
                    ws.Cells["B4"].PutValue(30);

                    // Save the workbook so we can load it with LoadOptions later
                    wbCreate.Save(tempXlsxPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Created temporary workbook at: {tempXlsxPath}");
                }

                // -----------------------------------------------------------------
                // 2. Load the workbook using LoadOptions (ensure file exists)
                // -----------------------------------------------------------------
                if (!File.Exists(tempXlsxPath))
                    throw new FileNotFoundException("The workbook file was not found.", tempXlsxPath);

                var loadOptions = new LoadOptions(LoadFormat.Xlsx);
                var workbook = new Workbook(tempXlsxPath, loadOptions);
                Console.WriteLine("Workbook loaded with LoadOptions.");

                // -----------------------------------------------------------------
                // 3. Set the printer paper size to Letter
                // -----------------------------------------------------------------
                workbook.Settings.PaperSize = PaperSizeType.PaperLetter;
                Console.WriteLine("Printer paper size set to Letter.");

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF
                // -----------------------------------------------------------------
                var pdfSaveOptions = new PdfSaveOptions
                {
                    // Ensure one page per sheet to make verification deterministic
                    OnePagePerSheet = true
                };
                workbook.Save(outputPdfPath, pdfSaveOptions);
                Console.WriteLine($"Workbook saved as PDF to: {outputPdfPath}");

                // -----------------------------------------------------------------
                // 5. Verify the PDF was created (basic verification)
                // -----------------------------------------------------------------
                if (!File.Exists(outputPdfPath))
                    throw new FileNotFoundException("The PDF file was not created.", outputPdfPath);

                var fileInfo = new FileInfo(outputPdfPath);
                if (fileInfo.Length > 0)
                {
                    Console.WriteLine("Verification succeeded: PDF file exists and is non‑empty.");
                }
                else
                {
                    Console.WriteLine("Verification failed: PDF file is empty.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Optional cleanup – comment out if you want to inspect the files
                // File.Delete(tempXlsxPath);
                // File.Delete(outputPdfPath);
            }
        }
    }
}
