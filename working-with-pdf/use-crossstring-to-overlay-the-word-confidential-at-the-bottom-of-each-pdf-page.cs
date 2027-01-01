using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfOverlay
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare the Excel workbook (load existing or create a sample)
                // -----------------------------------------------------------------
                string excelPath = args.Length > 0 ? args[0] : "SampleWorkbook.xlsx";
                Workbook workbook;

                if (File.Exists(excelPath))
                {
                    Console.WriteLine($"Loading workbook from \"{excelPath}\"...");
                    workbook = new Workbook(excelPath);
                }
                else
                {
                    Console.WriteLine("Excel file not found. Creating a sample workbook...");
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Report";

                    // Populate some sample data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["C1"].PutValue("Price");

                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(120);
                    sheet.Cells["C2"].PutValue(0.5);

                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(85);
                    sheet.Cells["C3"].PutValue(0.3);

                    sheet.Cells["A4"].PutValue("Total");
                    sheet.Cells["B4"].Formula = "=SUM(B2:B3)";
                    sheet.Cells["C4"].Formula = "=SUMPRODUCT(B2:B3,C2:C3)";

                    // Save the sample workbook for reference
                    workbook.Save(excelPath);
                    Console.WriteLine($"Sample workbook saved as \"{excelPath}\".");
                }

                // ---------------------------------------------------------------
                // 2. Add a footer with the word "Confidential" to each worksheet
                // ---------------------------------------------------------------
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    // Section 1 = center footer
                    ws.PageSetup.SetFooter(1, "Confidential");
                }

                // ---------------------------------------------------------------
                // 3. Convert the workbook to PDF using Aspose.Cells
                // ---------------------------------------------------------------
                string pdfPath = "WorkbookOutput.pdf";
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: one page per sheet (adjust as needed)
                    OnePagePerSheet = true
                };

                Console.WriteLine($"Saving workbook to PDF \"{pdfPath}\"...");
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine("PDF generation completed.");

                // ---------------------------------------------------------------
                // 4. Rename the final PDF (no additional overlay needed)
                // ---------------------------------------------------------------
                string finalPdfPath = "WorkbookOutput_Confidential.pdf";
                if (File.Exists(finalPdfPath))
                {
                    File.Delete(finalPdfPath);
                }

                // Ensure the source PDF exists before moving
                if (File.Exists(pdfPath))
                {
                    File.Move(pdfPath, finalPdfPath);
                    Console.WriteLine($"Final PDF saved as \"{finalPdfPath}\".");
                }
                else
                {
                    Console.Error.WriteLine($"Error: Expected PDF \"{pdfPath}\" was not created.");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}