// Title: Add page numbers and generation date header/footer to each PDF page when converting an Excel workbook with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# add page number header to PDF generated from Excel workbook | How to set header and footer with page count and date when saving Excel as PDF using Aspose.Cells | C# example for adding custom header/footer to each PDF page from an Excel file with Aspose.Cells | Use &P &N &D placeholders in Aspose.Cells to create PDF headers and footers | Configure PdfSaveOptions to disable OnePagePerSheet and add header/footer in C#
// Tags: Aspose.Cells set header footer PDF | C# add page numbers to PDF from Excel | PdfSaveOptions PDF/A-1b compliance Aspose.Cells | OnePagePerSheet false Excel to PDF conversion | Header placeholder &P &N Aspose.Cells | Footer placeholder &D Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AddHeaderFooterToPdf
{
    // The sample program checks for an input.xlsx file, creates a simple workbook if missing, loads the workbook, and applies a left-aligned header showing "Page &P of &N" and a centered footer with the generation date "Generated on &D" to every worksheet. It then configures PdfSaveOptions with PDF/A-1b compliance and disables OnePagePerSheet, finally saving the workbook as output.pdf while handling any exceptions.
    class Program
    {
        static void Main(string[] args)
        {
            // Define input and output file names
            const string inputExcelPath = "input.xlsx";
            const string outputPdfPath = "output.pdf";

            try
            {
                // Ensure the input Excel file exists; if not, create a simple workbook for demonstration
                if (!File.Exists(inputExcelPath))
                {
                    Console.WriteLine($"Input file \"{inputExcelPath}\" not found. Creating a sample workbook.");

                    Workbook sampleWorkbook = new Workbook();
                    Worksheet sheet = sampleWorkbook.Worksheets[0];
                    sheet.Name = "SampleData";

                    // Populate some data
                    sheet.Cells["A1"].PutValue("Product");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["C1"].PutValue("Price");

                    sheet.Cells["A2"].PutValue("Apple");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["C2"].PutValue(0.5);

                    sheet.Cells["A3"].PutValue("Banana");
                    sheet.Cells["B3"].PutValue(20);
                    sheet.Cells["C3"].PutValue(0.3);

                    // Save the sample workbook
                    sampleWorkbook.Save(inputExcelPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook saved as \"{inputExcelPath}\".");
                }

                // Load the workbook from the Excel file
                Workbook workbook = new Workbook(inputExcelPath);
                Console.WriteLine($"Workbook \"{inputExcelPath}\" loaded successfully. Worksheets count: {workbook.Worksheets.Count}");

                // Add header and footer with page numbers to each worksheet
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    PageSetup pageSetup = ws.PageSetup;

                    // Header: left section shows "Page X of Y"
                    // &P = current page number, &N = total pages
                    pageSetup.SetHeader(0, "Page &P of &N");

                    // Footer: center section shows generation date
                    pageSetup.SetFooter(1, "Generated on &D");

                    // Optional: you can also set right header/footer if needed
                    // pageSetup.SetHeader(2, "Confidential");
                    // pageSetup.SetFooter(2, "Company XYZ");
                }

                // Configure PDF save options (optional but demonstrates direct API usage)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: create a PDF/A-1b compliant document
                    Compliance = PdfCompliance.PdfA1b,

                    // Example: keep all worksheets on a single PDF page each (set false to allow multiple pages per sheet)
                    OnePagePerSheet = false
                };

                // Save the workbook as PDF with the defined options
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF file saved successfully as \"{outputPdfPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
