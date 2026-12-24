using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace HyperlinkPdfExportDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string pdfFilePath = "hyperlinks.pdf";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add a hyperlink to cell A1
                worksheet.Cells["A1"].PutValue("Aspose Hyperlink");
                // Parameters: firstRow, firstColumn, totalRows, totalColumns, address
                worksheet.Hyperlinks.Add(0, 0, 1, 1, "https://www.aspose.com");

                // 3. Add a shape (rectangle) with its own hyperlink
                // Parameters: upperLeftRow, upperLeftColumn, top, left, width, height
                Aspose.Cells.Drawing.Shape shape = worksheet.Shapes.AddRectangle(5, 5, 100, 30, 200, 50);
                shape.Hyperlink.Address = "https://www.example.com";
                shape.Hyperlink.ScreenTip = "Open Example.com";

                // 4. Configure PDF save options (optional customizations)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: set PDF/A-1b compliance to ensure broad compatibility
                    Compliance = PdfCompliance.PdfA1b,
                    // Keep each worksheet on a separate page (default is true)
                    OnePagePerSheet = true
                };

                // 5. Save the workbook as PDF using the configured options
                workbook.Save(pdfFilePath, pdfOptions);
                Console.WriteLine($"Workbook successfully saved to PDF: {pdfFilePath}");

                // 6. Verify that the hyperlinks are embedded in the PDF
                // Simple verification by searching for the URL strings in the PDF binary
                // (A more robust approach would use Aspose.Pdf to inspect annotations)
                if (!File.Exists(pdfFilePath))
                {
                    Console.WriteLine("Error: PDF file was not created.");
                    return;
                }

                byte[] pdfBytes = File.ReadAllBytes(pdfFilePath);
                string pdfContent = Encoding.UTF8.GetString(pdfBytes);

                bool containsAsposeLink = pdfContent.Contains("https://www.aspose.com");
                bool containsExampleLink = pdfContent.Contains("https://www.example.com");

                Console.WriteLine("Verification results:");
                Console.WriteLine($" - Aspose hyperlink present: {containsAsposeLink}");
                Console.WriteLine($" - Example.com hyperlink present: {containsExampleLink}");

                if (containsAsposeLink && containsExampleLink)
                {
                    Console.WriteLine("All hyperlinks are correctly embedded in the PDF.");
                }
                else
                {
                    Console.WriteLine("One or more hyperlinks are missing in the PDF.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}