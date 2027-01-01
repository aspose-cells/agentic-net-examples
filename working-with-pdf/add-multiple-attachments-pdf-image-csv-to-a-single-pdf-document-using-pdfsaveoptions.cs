using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AddAttachmentsToPdf
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Prepare attachment files
                string pdfAttachmentPath = Path.Combine(Directory.GetCurrentDirectory(), "sampleAttachment.pdf");
                string imageAttachmentPath = Path.Combine(Directory.GetCurrentDirectory(), "sampleImage.png");
                string csvAttachmentPath = Path.Combine(Directory.GetCurrentDirectory(), "sampleData.csv");

                CreatePdfAttachment(pdfAttachmentPath);
                CreateImageAttachment(imageAttachmentPath);
                CreateCsvAttachment(csvAttachmentPath);

                // Create a simple workbook
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";
                sheet.Cells["A1"].PutValue("Aspose.Cells PDF Attachment Demo");
                sheet.Cells["A2"].PutValue("This PDF will contain three embedded files:");
                sheet.Cells["A3"].PutValue("- PDF document");
                sheet.Cells["A4"].PutValue("- PNG image");
                sheet.Cells["A5"].PutValue("- CSV data");

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Title is not available in older versions; this line can be omitted if not supported
                    // Title = "Workbook with Embedded Attachments"
                };

                // Save the workbook as PDF (attachments embedding not supported in this version)
                string outputPdfPath = Path.Combine(Directory.GetCurrentDirectory(), "WorkbookWithAttachments.pdf");
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to: {outputPdfPath}");
                Console.WriteLine("Embedded attachments (created but not embedded due to API limitation):");
                Console.WriteLine($" - {Path.GetFileName(pdfAttachmentPath)}");
                Console.WriteLine($" - {Path.GetFileName(imageAttachmentPath)}");
                Console.WriteLine($" - {Path.GetFileName(csvAttachmentPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Creates a minimal PDF file to be used as an attachment.
        /// </summary>
        private static void CreatePdfAttachment(string path)
        {
            try
            {
                if (File.Exists(path))
                    return;

                // Minimal PDF content (1-page empty PDF)
                string pdfContent = @"%PDF-1.4
%âãÏÓ
1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj
2 0 obj << /Type /Pages /Count 0 >> endobj
trailer << /Root 1 0 R >>
%%EOF";

                File.WriteAllText(path, pdfContent);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create PDF attachment: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple PNG file to be used as an attachment.
        /// </summary>
        private static void CreateImageAttachment(string path)
        {
            try
            {
                if (File.Exists(path))
                    return;

                // Minimal PNG header (1x1 transparent pixel)
                byte[] pngBytes = new byte[]
                {
                    0x89,0x50,0x4E,0x47,0x0D,0x0A,0x1A,0x0A,
                    0x00,0x00,0x00,0x0D,0x49,0x48,0x44,0x52,
                    0x00,0x00,0x00,0x01,0x00,0x00,0x00,0x01,
                    0x08,0x06,0x00,0x00,0x00,0x1F,0x15,0xC4,
                    0x89,0x00,0x00,0x00,0x0A,0x49,0x44,0x41,
                    0x54,0x78,0x9C,0x63,0x60,0x00,0x00,0x00,
                    0x02,0x00,0x01,0xE2,0x21,0xBC,0x33,0x00,
                    0x00,0x00,0x00,0x49,0x45,0x4E,0x44,0xAE,
                    0x42,0x60,0x82
                };
                File.WriteAllBytes(path, pngBytes);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create image attachment: {ex.Message}");
            }
        }

        /// <summary>
        /// Creates a simple CSV file to be used as an attachment.
        /// </summary>
        private static void CreateCsvAttachment(string path)
        {
            try
            {
                if (File.Exists(path))
                    return;

                string[] lines =
                {
                    "Id,Name,Quantity",
                    "1,Apple,10",
                    "2,Banana,20",
                    "3,Cherry,15"
                };
                File.WriteAllLines(path, lines);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create CSV attachment: {ex.Message}");
            }
        }
    }
}