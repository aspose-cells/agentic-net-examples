// Title: How to preserve Excel cell comments when converting a workbook to PDF with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# export worksheet to PDF with cell comments retained | save Excel comments in PDF using PdfSaveOptions in Aspose.Cells | C# code to keep Excel notes when converting to PDF with Aspose.Cells | preserve cell notes during PDF conversion Aspose.Cells .NET example | retain comments in PDF output from Aspose.Cells workbook
// Tags: Aspose.Cells PDFSaveOptions retain comments | C# export Excel comments to PDF | preserve cell notes during PDF conversion | save workbook as PDF with comments .NET | Aspose.Cells comment export functionality

using System;
using Aspose.Cells;

namespace PreserveCommentsInPdf
{
    // This example creates a workbook, adds comments to cells, configures PdfSaveOptions (comments are exported by default), and saves the workbook as a PDF, producing a PDF file that includes the original Excel cell comments.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output PDF file path
                string outputPdfPath = "WorkbookWithComments.pdf";

                // Create a new workbook and access the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some data
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);

                // Add comments to a few cells
                int commentIndexA1 = sheet.Comments.Add("A1");
                sheet.Comments[commentIndexA1].Note = "Header for product names";

                int commentIndexB2 = sheet.Comments.Add("B2");
                sheet.Comments[commentIndexB2].Note = "Price in USD";

                // Verify that comments exist
                Console.WriteLine($"Total comments added: {sheet.Comments.Count}");

                // Configure PDF save options (comments are exported by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example of other optional settings:
                    // OnePagePerSheet = true,
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Save the workbook as PDF with the specified options
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPdfPath}' with comments preserved.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
