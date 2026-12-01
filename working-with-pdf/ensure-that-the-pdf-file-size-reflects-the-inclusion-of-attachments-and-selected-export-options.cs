// Title: Create a PDF with an embedded OLE attachment and advanced PDF options, then compare its file size using Aspose.Cells for .NET
// Common Searches: how to add a text file as an OLE object in an Aspose.Cells worksheet and export to PDF C# | Aspose.Cells PDFSaveOptions PDF/A-1b compliance and custom properties example in C# | measure size difference between PDFs with and without OLE attachments using Aspose.Cells | apply password protection and permissions when saving a workbook as PDF with Aspose.Cells | embed OLE object in Excel and generate PDF with document structure export using Aspose.Cells
// Tags: add OLE object worksheet Aspose.Cells | PdfSaveOptions PDF/A compliance Aspose.Cells | export custom properties PDF Aspose.Cells | PdfSecurityOptions password protection Aspose.Cells | compare PDF file size Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfAttachmentDemo
{
    // The sample creates a workbook, saves a baseline PDF, writes a text file, embeds it as an OLE object in the worksheet, configures PdfSaveOptions with custom properties export, PDF/A‑1b compliance, document structure export, and security settings, saves a second PDF, and reports the size increase caused by the attachment and the advanced options.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 0. Prepare output folder
                // -----------------------------------------------------------------
                string outputDir = Path.Combine(Directory.GetCurrentDirectory(), "Output");
                Directory.CreateDirectory(outputDir);

                string pdfWithoutAttachmentPath = Path.Combine(outputDir, "Workbook_NoAttachment.pdf");
                string pdfWithAttachmentPath = Path.Combine(outputDir, "Workbook_WithAttachment.pdf");
                string attachmentFilePath = Path.Combine(outputDir, "attachment.txt");

                // -----------------------------------------------------------------
                // 1. Create a simple workbook with some data
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                cells["A1"].PutValue("Aspose.Cells PDF Attachment Demo");
                cells["A2"].PutValue("Date:");
                cells["B2"].PutValue(DateTime.Now);
                cells["A3"].PutValue("Value:");
                cells["B3"].PutValue(12345);

                // -----------------------------------------------------------------
                // 2. Save PDF without any attachment or special options (baseline size)
                // -----------------------------------------------------------------
                PdfSaveOptions baselineOptions = new PdfSaveOptions(); // default options
                workbook.Save(pdfWithoutAttachmentPath, baselineOptions);

                long baselineSize = new FileInfo(pdfWithoutAttachmentPath).Length;
                Console.WriteLine($"Baseline PDF size (no attachment, default options): {baselineSize} bytes");

                // -----------------------------------------------------------------
                // 3. Prepare an attachment file (simple text file)
                // -----------------------------------------------------------------
                try
                {
                    File.WriteAllText(attachmentFilePath, "This is a sample attachment file.\nIt will be embedded as an OLE object.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating attachment file: {ex.Message}");
                    return;
                }

                // -----------------------------------------------------------------
                // 4. Add the attachment as an OLE object to the worksheet
                // -----------------------------------------------------------------
                if (File.Exists(attachmentFilePath))
                {
                    try
                    {
                        // The older Aspose.Cells API requires image data for OLE objects.
                        // We read the file bytes and pass them; oleObjectType and oleObjectFormat are set to 0 (default).
                        byte[] fileData = File.ReadAllBytes(attachmentFilePath);
                        sheet.Shapes.AddOleObject(5, 0, 100, 100, 0, 0, fileData);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error adding OLE object: {ex.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("Attachment file not found; skipping OLE object insertion.");
                }

                // -----------------------------------------------------------------
                // 5. Configure PDF save options with custom properties export and security
                // -----------------------------------------------------------------
                PdfSaveOptions advancedOptions = new PdfSaveOptions
                {
                    // Export custom document properties as standard entries in the PDF Info dictionary
                    CustomPropertiesExport = PdfCustomPropertiesExport.Standard,

                    // Set PDF/A compliance (affects file size and features)
                    Compliance = PdfCompliance.PdfA1b,

                    // Export document structure (adds extra data)
                    ExportDocumentStructure = true
                };

                // Configure security options (adds encryption metadata)
                PdfSecurityOptions security = new PdfSecurityOptions
                {
                    OwnerPassword = "ownerPassword123",
                    UserPassword = "userPassword123",
                    AccessibilityExtractContent = true,
                    ExtractContentPermission = false,
                    PrintPermission = true,
                    ModifyDocumentPermission = true
                };
                advancedOptions.SecurityOptions = security;

                // -----------------------------------------------------------------
                // 6. Save PDF with attachment and advanced options
                // -----------------------------------------------------------------
                workbook.Save(pdfWithAttachmentPath, advancedOptions);

                long advancedSize = new FileInfo(pdfWithAttachmentPath).Length;
                Console.WriteLine($"Advanced PDF size (with attachment & options): {advancedSize} bytes");

                // -----------------------------------------------------------------
                // 7. Report size difference
                // -----------------------------------------------------------------
                long sizeDifference = advancedSize - baselineSize;
                Console.WriteLine($"Size increase due to attachment and options: {sizeDifference} bytes");

                // -----------------------------------------------------------------
                // 8. Clean up temporary attachment file (optional)
                // -----------------------------------------------------------------
                try
                {
                    if (File.Exists(attachmentFilePath))
                    {
                        File.Delete(attachmentFilePath);
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Warning: Could not delete temporary attachment file. {ex.Message}");
                }

                Console.WriteLine("PDF generation completed. Check the Output folder for results.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
        }
    }
}
