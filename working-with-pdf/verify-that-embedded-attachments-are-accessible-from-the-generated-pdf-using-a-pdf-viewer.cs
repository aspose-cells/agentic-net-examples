// Title: How to embed a text file as an OLE object in an Excel workbook and confirm the attachment appears in the saved PDF using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# embed text file as OLE object and export to PDF | verify OLE attachment in PDF generated from Excel with Aspose.Cells | add OLE object to worksheet shape and save as PDF using Aspose.Cells .NET | C# code to create PDF with embedded file attachment from an Excel workbook | check embedded attachment visibility in PDF viewer after Aspose.Cells export
// Tags: Excel workbook OLE insertion using Aspose.Cells API | PDF export with embedded file attachment .NET | worksheet shape OLE insertion C# | Aspose.Cells PDF attachment validation | generate PDF from Excel with OLE file embed

using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsPdfAttachmentVerification
{
    // The example creates a temporary folder, writes a sample text file, embeds it as an OLE object (icon) in the first worksheet of a new workbook, saves the workbook as a PDF with Aspose.Cells, and instructs the user to open the PDF in a viewer to verify that the attachment is present.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a working directory
                string workDir = Path.Combine(Directory.GetCurrentDirectory(), "Work");
                Directory.CreateDirectory(workDir);

                string attachmentPath = Path.Combine(workDir, "SampleAttachment.txt");
                string pdfPath = Path.Combine(workDir, "WorkbookWithAttachment.pdf");

                // 1. Create a simple text file to embed as an OLE object
                File.WriteAllText(attachmentPath, "This is a sample attachment used for verification.");

                // Ensure the attachment file exists before proceeding
                if (!File.Exists(attachmentPath))
                {
                    Console.WriteLine($"Attachment file not found: {attachmentPath}");
                    return;
                }

                // 2. Create a workbook and embed the attachment as an OLE object
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Data";

                // Add visible data
                sheet.Cells["A1"].PutValue("Workbook with embedded attachment");
                sheet.Cells["A2"].PutValue("See the attached file in the generated PDF.");

                // Read the attachment bytes (required by the AddOleObject overload)
                byte[] oleData;
                try
                {
                    oleData = File.ReadAllBytes(attachmentPath);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to read attachment bytes: {ex.Message}");
                    return;
                }

                // Add OLE object (appears as an icon)
                int row = 4;      // zero‑based row index
                int column = 1;   // zero‑based column index
                int height = 100; // points
                int width = 200;  // points

                // The overload requires oleObjectId and oleObjectType; using 0 for defaults
                sheet.Shapes.AddOleObject(row, column, height, width, 0, 0, oleData);

                // 3. Save the workbook as PDF (OLE objects are embedded by default)
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                try
                {
                    workbook.Save(pdfPath, pdfOptions);
                    Console.WriteLine($"PDF saved to: {pdfPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to save PDF: {ex.Message}");
                    return;
                }

                // 4. Inform the user to verify the attachment manually
                Console.WriteLine("Open the generated PDF in a PDF viewer and verify that the attachment is present.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
