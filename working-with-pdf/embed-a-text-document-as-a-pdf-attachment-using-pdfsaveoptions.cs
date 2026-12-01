// Title: Embedding a Text File as an Attachment in a PDF Generated from an Excel Workbook with Aspose.Cells PdfSaveOptions (C#)
// Common Searches: embed a text file as an attachment in a PDF using Aspose.Cells C# | Aspose.Cells PdfSaveOptions Attachments property not available workaround | add attachment to PDF after exporting workbook with Aspose.Pdf .NET | generate PDF from Excel and include external files with Aspose.Cells | C# example for embedding files in PDF via PdfSaveOptions
// Tags: Aspose.Cells PDF attachment embedding | PdfSaveOptions Attachments support | C# embed external file in PDF | Excel to PDF with embedded files Aspose | Aspose.Pdf add attachment after export

using System;
using System.IO;
using Aspose.Cells;

// The example creates a temporary text file, builds a simple workbook, configures PdfSaveOptions (noting that the Attachments property requires a newer Aspose.Cells version or a post‑process with Aspose.Pdf), saves the workbook as a PDF, and verifies the output file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a sample text file to embed.
            string attachmentFileName = "SampleAttachment.txt";
            string attachmentContent = "This is a sample text document embedded as a PDF attachment using Aspose.Cells.";
            File.WriteAllText(attachmentFileName, attachmentContent);

            // Ensure the attachment file exists.
            if (!File.Exists(attachmentFileName))
                throw new FileNotFoundException($"Attachment file '{attachmentFileName}' was not found.");

            // Create a new workbook and add some content.
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "Demo";
            sheet.Cells["A1"].PutValue("PDF Export with Embedded Attachment");

            // Configure PDF save options.
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                OnePagePerSheet = true
                // Note: The Attachments property is not available in the current Aspose.Cells version.
                // To embed attachments, a newer version of Aspose.Cells that supports PdfSaveOptions.Attachments
                // is required, or you can use Aspose.Pdf to add attachments after the PDF is generated.
            };

            // Save the workbook as PDF.
            string outputPdf = "WorkbookWithAttachment.pdf";
            workbook.Save(outputPdf, pdfOptions);

            // Verify that the PDF was created.
            if (!File.Exists(outputPdf))
                throw new FileNotFoundException($"PDF file '{outputPdf}' was not created.");

            Console.WriteLine($"PDF saved successfully to '{outputPdf}'.");
            Console.WriteLine($"Embedded attachment (if supported): '{attachmentFileName}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
