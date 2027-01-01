using System;
using System.IO;
using Aspose.Cells;

namespace EmbedImageAsPdfAttachment
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            const string workbookPath = "Sample.xlsx";
            const string imagePath = "SampleImage.png";
            const string outputPdfPath = "ResultWithAttachment.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Prepare a workbook (create a simple one if the file does not exist)
                // ------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Cells["A1"].PutValue("Demo: PDF with embedded image attachment");
                    workbook.Save(workbookPath, SaveFormat.Xlsx);
                }

                // ------------------------------------------------------------
                // 2. Load the image that will be embedded as an attachment
                // ------------------------------------------------------------
                if (!File.Exists(imagePath))
                {
                    Console.WriteLine($"Image file not found: {imagePath}");
                    return;
                }

                byte[] imageBytes = File.ReadAllBytes(imagePath);

                // ------------------------------------------------------------
                // 3. Configure PdfSaveOptions
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: make the PDF one page per worksheet (optional)
                    OnePagePerSheet = true
                };

                // ------------------------------------------------------------
                // 4. Attempt to add the image as a PDF attachment (requires Aspose.Cells.Pdf)
                // ------------------------------------------------------------
                try
                {
                    // Load the PdfAttachment type via reflection to avoid a hard compile‑time dependency
                    Type attachmentType = Type.GetType("Aspose.Cells.Pdf.PdfAttachment, Aspose.Cells.Pdf");
                    var attachmentsProp = typeof(PdfSaveOptions).GetProperty("Attachments");
                    if (attachmentType != null && attachmentsProp != null)
                    {
                        // Create an instance of PdfAttachment(name, content)
                        object attachmentInstance = Activator.CreateInstance(
                            attachmentType,
                            Path.GetFileName(imagePath),
                            imageBytes);

                        // Get the collection and invoke Add(attachment)
                        object attachmentsCollection = attachmentsProp.GetValue(pdfOptions);
                        var addMethod = attachmentsCollection.GetType().GetMethod("Add");
                        addMethod.Invoke(attachmentsCollection, new[] { attachmentInstance });

                        Console.WriteLine($"Attachment '{Path.GetFileName(imagePath)}' added to PDF options.");
                    }
                    else
                    {
                        Console.WriteLine("PdfAttachment feature not available. Skipping attachment.");
                    }
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Failed to add PDF attachment: " + ex.Message);
                }

                // ------------------------------------------------------------
                // 5. Ensure output directory exists
                // ------------------------------------------------------------
                string outputDir = Path.GetDirectoryName(outputPdfPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ------------------------------------------------------------
                // 6. Save the workbook as PDF (with attachment if added)
                // ------------------------------------------------------------
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to '{outputPdfPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF with attachment:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}