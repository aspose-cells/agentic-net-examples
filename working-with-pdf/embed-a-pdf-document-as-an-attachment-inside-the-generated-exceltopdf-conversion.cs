// Title: Add a PDF attachment to an Excel‑to‑PDF conversion using Aspose.Cells and Aspose.Pdf in C#
// Common Searches: c# convert xlsx to pdf and embed another pdf as attachment using Aspose | how to attach a PDF file to a PDF generated from Excel with Aspose.Cells in .NET | using reflection to add a file specification to a PDF with Aspose.Pdf after Excel conversion | programmatically add secondary PDF to Aspose.Cells PDF output in C# | fallback to copy intermediate PDF when Aspose.Pdf assembly is unavailable
// Tags: Aspose.Cells Excel to PDF conversion C# | Aspose.Pdf add file attachment C# | PDF attachment via reflection Aspose.Pdf | intermediate PDF handling Aspose.Cells | fallback copy PDF when Aspose.Pdf missing

using System;
using System.IO;
using System.Reflection;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExcelToPdfWithAttachment
{
    // The sample verifies the Excel and attachment files, converts the workbook to an intermediate PDF with Aspose.Cells, then loads Aspose.Pdf via reflection to create a Document and a FileSpecification, adds the PDF as an attachment, and saves the final PDF. If Aspose.Pdf cannot be loaded, it falls back to copying the intermediate PDF, and cleans up temporary files.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed or pass via command‑line arguments
            string excelPath = "input.xlsx";
            string pdfAttachmentPath = "attachment.pdf";
            string intermediatePdfPath = "output_intermediate.pdf";
            string finalPdfPath = "output_with_attachment.pdf";

            try
            {
                // ------------------------------------------------------------
                // 1. Verify source files exist
                // ------------------------------------------------------------
                if (!File.Exists(excelPath))
                    throw new FileNotFoundException($"Excel file not found: {excelPath}");

                if (!File.Exists(pdfAttachmentPath))
                    throw new FileNotFoundException($"PDF attachment not found: {pdfAttachmentPath}");

                // ------------------------------------------------------------
                // 2. Load the Excel workbook and convert to PDF using Aspose.Cells
                // ------------------------------------------------------------
                using (Workbook workbook = new Workbook(excelPath))
                {
                    PdfSaveOptions pdfSaveOptions = new PdfSaveOptions
                    {
                        OnePagePerSheet = false,
                        Compliance = PdfCompliance.PdfA1b
                    };

                    workbook.Save(intermediatePdfPath, pdfSaveOptions);
                    Console.WriteLine($"Excel converted to PDF: {intermediatePdfPath}");
                }

                // ------------------------------------------------------------
                // 3. Verify the intermediate PDF was created
                // ------------------------------------------------------------
                if (!File.Exists(intermediatePdfPath))
                    throw new FileNotFoundException($"Intermediate PDF not created: {intermediatePdfPath}");

                // ------------------------------------------------------------
                // 4. Attempt to add the PDF attachment using Aspose.Pdf (loaded via reflection)
                // ------------------------------------------------------------
                try
                {
                    // Load Aspose.Pdf assembly at runtime
                    Assembly pdfAssembly = Assembly.Load("Aspose.Pdf");
                    Type documentType = pdfAssembly.GetType("Aspose.Pdf.Document");
                    Type fileSpecType = pdfAssembly.GetType("Aspose.Pdf.FileSpecification");

                    if (documentType == null || fileSpecType == null)
                        throw new InvalidOperationException("Required Aspose.Pdf types not found.");

                    // Create Document instance for the intermediate PDF
                    object pdfDocument = Activator.CreateInstance(documentType, intermediatePdfPath);

                    // Create FileSpecification for the attachment
                    object attachmentSpec = Activator.CreateInstance(fileSpecType, pdfAttachmentPath);
                    PropertyInfo descProp = fileSpecType.GetProperty("Description");
                    PropertyInfo nameProp = fileSpecType.GetProperty("FileName");
                    descProp?.SetValue(attachmentSpec, "Embedded PDF attachment");
                    nameProp?.SetValue(attachmentSpec, Path.GetFileName(pdfAttachmentPath));

                    // Add the attachment to the PDF document
                    PropertyInfo attachmentsProp = documentType.GetProperty("Attachments");
                    object attachments = attachmentsProp?.GetValue(pdfDocument);
                    MethodInfo addMethod = attachments?.GetType().GetMethod("Add");
                    addMethod?.Invoke(attachments, new[] { attachmentSpec });

                    // Save the final PDF with the attachment
                    MethodInfo saveMethod = documentType.GetMethod("Save", new[] { typeof(string) });
                    saveMethod?.Invoke(pdfDocument, new object[] { finalPdfPath });

                    Console.WriteLine($"Final PDF with attachment saved: {finalPdfPath}");
                }
                catch (Exception ex)
                {
                    // If Aspose.Pdf is not available, fall back to saving the intermediate PDF as final output
                    Console.Error.WriteLine("Attachment step skipped (Aspose.Pdf not available or error occurred):");
                    Console.Error.WriteLine(ex.Message);
                    File.Copy(intermediatePdfPath, finalPdfPath, true);
                    Console.WriteLine($"Final PDF saved without attachment: {finalPdfPath}");
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up the intermediate file if you don't need it
                try
                {
                    if (File.Exists(intermediatePdfPath))
                        File.Delete(intermediatePdfPath);
                }
                catch
                {
                    // Ignored – not critical
                }
            }
        }
    }
}
