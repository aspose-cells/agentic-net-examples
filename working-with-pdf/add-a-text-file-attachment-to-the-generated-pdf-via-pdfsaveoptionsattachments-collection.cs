using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsPdfAttachmentDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string pdfPath = "WorkbookWithAttachment.pdf";
            const string attachmentPath = "SampleAttachment.txt";

            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a simple workbook with some data
                // ------------------------------------------------------------
                var workbook = new Workbook();
                var sheet = workbook.Worksheets[0];
                var cells = sheet.Cells;

                cells["A1"].PutValue("Product");
                cells["B1"].PutValue("Quantity");
                cells["A2"].PutValue("Apple");
                cells["B2"].PutValue(120);
                cells["A3"].PutValue("Banana");
                cells["B3"].PutValue(85);
                cells["A4"].PutValue("Orange");
                cells["B4"].PutValue(60);

                // ------------------------------------------------------------
                // 2. Create a sample text file that will be attached to the PDF
                // ------------------------------------------------------------
                try
                {
                    File.WriteAllText(attachmentPath,
                        $"This is a sample text file attached to the PDF.{Environment.NewLine}Generated on: {DateTime.Now}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to create attachment file:");
                    Console.WriteLine(ex.Message);
                }

                // ------------------------------------------------------------
                // 3. Configure PDF save options
                // ------------------------------------------------------------
                var pdfOptions = new PdfSaveOptions
                {
                    Compliance = PdfCompliance.PdfA1b,
                    OnePagePerSheet = true
                };

                // Note: Aspose.Cells for .NET does not provide an Attachments collection on PdfSaveOptions.
                // To embed attachments, you would need to use Aspose.Pdf after the PDF is generated.

                // ------------------------------------------------------------
                // 4. Save the workbook as PDF
                // ------------------------------------------------------------
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"PDF saved successfully to '{pdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up the temporary attachment file if it still exists
                if (File.Exists(attachmentPath))
                {
                    try
                    {
                        File.Delete(attachmentPath);
                    }
                    catch
                    {
                        // Ignored – the file may be locked by another process.
                    }
                }
            }
        }
    }
}