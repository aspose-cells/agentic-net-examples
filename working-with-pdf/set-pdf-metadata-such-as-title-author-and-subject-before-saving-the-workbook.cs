// Title: How to embed Title, Author, and Subject metadata into a PDF generated from an Aspose.Cells workbook in C#
// Common Searches: C# Aspose.Cells set PDF document title author and subject before saving | embed custom metadata into PDF when converting Excel to PDF using Aspose.Cells | Aspose.Cells PdfSaveOptions configure PDF/A‑1b compliance with metadata | set built‑in document properties to appear as PDF metadata in Aspose.Cells | save workbook as PDF with title and author metadata using Aspose.Cells .NET
// Tags: Aspose.Cells set built‑in document properties | PDF metadata embedding with Aspose.Cells | PdfSaveOptions PDF/A‑1b compliance Aspose.Cells | C# convert workbook to PDF with metadata | Aspose.Cells workbook.Save PDF metadata

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace SetPdfMetadataExample
{
    // The example creates a new workbook, adds sample data, assigns built‑in document properties (Title, Author, Subject) which are transferred to PDF metadata, configures PdfSaveOptions (including optional PDF/A‑1b compliance and one page per sheet), and saves the workbook as a PDF file that contains the specified metadata.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add some sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate a few cells so the PDF has visible content.
                sheet.Cells["A1"].PutValue("Aspose.Cells PDF Metadata Demo");
                sheet.Cells["A2"].PutValue("This PDF will contain custom metadata.");
                sheet.Cells["A3"].PutValue(DateTime.Now.ToString("yyyy-MM-dd HH:mm:ss"));

                // -----------------------------------------------------------------
                // 2. Set built‑in document properties (these are transferred to PDF
                //    metadata when the workbook is saved as PDF).
                // -----------------------------------------------------------------
                workbook.BuiltInDocumentProperties["Title"].Value = "Sample PDF Title";
                workbook.BuiltInDocumentProperties["Author"].Value = "John Doe";
                workbook.BuiltInDocumentProperties["Subject"].Value = "Demonstration of PDF metadata with Aspose.Cells";

                // -----------------------------------------------------------------
                // 3. Configure PDF save options (optional, but shown for completeness).
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Example: create a PDF/A‑1b compliant file.
                    // Remove or change this line if PDF/A compliance is not required.
                    Compliance = PdfCompliance.PdfA1b,

                    // One page per worksheet (default is true for most cases).
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF. The metadata set above will be embedded
                //    into the resulting PDF file.
                // -----------------------------------------------------------------
                string outputPath = "WorkbookWithMetadata.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook successfully saved as PDF with metadata to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
