// Title: Keep Excel cell hyperlinks clickable when saving to PDF using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# convert Excel to PDF while preserving hyperlink functionality | save workbook as PDF with active links using Aspose.Cells .NET | C# code to retain Excel hyperlink after PDF export with Aspose.Cells | how to ensure PDF output contains clickable URLs from Excel in Aspose.Cells | Aspose.Cells PDF export maintain hyperlink clickability in generated PDF
// Tags: Aspose.Cells PDF export hyperlink support | Excel to PDF conversion with clickable links C# | preserve cell hyperlinks during PDF generation Aspose.Cells | hyperlink preservation in Aspose.Cells PDF output | C# retain active URLs in PDF exported from Excel

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace PreserveHyperlinksPdfDemo
{
    // The example checks for an existing Excel file, creates a workbook with a hyperlink in cell B2 if needed, sets display text, configures PdfSaveOptions (including OnePagePerSheet and PdfA1b compliance), and saves the workbook as a PDF. The resulting PDF retains the original Excel hyperlink as a clickable link.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for the Excel source file and the resulting PDF file
            string excelPath = "HyperlinkDemo.xlsx";
            string pdfPath = "HyperlinkDemo.pdf";

            try
            {
                Workbook workbook;

                // If the source Excel file does not exist, create a new workbook and add a hyperlink
                if (!File.Exists(excelPath))
                {
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Demo";

                    // Put some visible text in the cell
                    sheet.Cells["A1"].PutValue("Click the link below:");

                    // Add a hyperlink to cell B2 (display text will be the URL itself)
                    // Parameters: firstRow, firstColumn, totalRows, totalColumns, hyperlink address
                    sheet.Hyperlinks.Add(1, 1, 1, 1, "https://www.aspose.com");

                    // Set the display text of the hyperlink
                    sheet.Cells["B2"].PutValue("Aspose.Cells Home");

                    // Save the workbook so we can inspect the Excel file if needed
                    workbook.Save(excelPath);
                    Console.WriteLine($"Created sample workbook with hyperlink: {excelPath}");
                }
                else
                {
                    // Load the existing workbook
                    workbook = new Workbook(excelPath);
                    Console.WriteLine($"Loaded existing workbook: {excelPath}");
                }

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example of additional options – you can adjust as required
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved as PDF with clickable hyperlinks: {pdfPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
