// Title: Create a PDF/A‑3u compliant PDF with embedded XML accessibility metadata from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to generate PDF/A-3u compliant PDF with accessibility XML using Aspose.Cells C# | Aspose.Cells C# export Excel to PDF/A-3u and embed custom XML metadata for accessibility | set PDF/A-3u compliance and add document structure tags in Aspose.Cells PDF save options | embed custom document property XML for PDF accessibility with Aspose.Cells .NET | configure PdfSecurityOptions to allow content extraction for assistive tools in Aspose.Cells
// Tags: Aspose.Cells PDF/A-3u export | XML accessibility metadata embedding | ExportDocumentStructure tag generation | CustomDocumentProperties XML storage | PdfSecurityOptions content extraction flag

using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Rendering.PdfSecurity;

namespace AsposeCellsPdfA3uExample
{
    // The example creates a workbook, fills it with data, sets built‑in document properties, adds a custom document property containing XML accessibility metadata, configures PdfSaveOptions for PDF/A‑3u compliance (including ExportDocumentStructure and embedding standard Windows fonts), applies PdfSecurityOptions to enable content extraction for assistive technologies, and saves the workbook as a PDF/A‑3u file with the embedded XML metadata.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook and add some sample data
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            cells["A1"].PutValue("Product");
            cells["B1"].PutValue("Quantity");
            cells["A2"].PutValue("Apples");
            cells["B2"].PutValue(120);
            cells["A3"].PutValue("Oranges");
            cells["B3"].PutValue(85);
            cells["A4"].PutValue("Total");
            cells["B4"].Formula = "SUM(B2:B3)";

            // Calculate formulas so that the total is evaluated
            workbook.CalculateFormula();

            // Set built‑in document properties – these become PDF metadata
            workbook.BuiltInDocumentProperties.Title = "Sales Report";
            workbook.BuiltInDocumentProperties.Subject = "Quarterly sales data";
            workbook.BuiltInDocumentProperties.Keywords = "sales,report,quarterly";
            workbook.BuiltInDocumentProperties.Author = "Acme Corp Analytics";

            // Add a custom document property that contains XML metadata
            // This XML can be used by assistive technologies for enhanced accessibility
            string xmlMetadata = @"<Accessibility>
    <Language>en-US</Language>
    <Description>Quarterly sales report with product quantities.</Description>
    <Tags>
        <Tag>sales</Tag>
        <Tag>report</Tag>
        <Tag>accessibility</Tag>
    </Tags>
</Accessibility>";
            workbook.CustomDocumentProperties.Add("AccessibilityMetadata", xmlMetadata);

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Set PDF/A‑3u compliance
                Compliance = PdfCompliance.PdfA3u,

                // Export document structure (tags) for better accessibility
                ExportDocumentStructure = true,

                // Embed standard Windows fonts (required for PDF/A compliance)
                EmbedStandardWindowsFonts = true
            };

            // Configure PDF security options to allow content extraction for accessibility tools
            PdfSecurityOptions securityOptions = new PdfSecurityOptions
            {
                // No passwords – we only need to set the accessibility flag
                AccessibilityExtractContent = true,

                // Keep other permissions open (default values)
                ExtractContentPermission = true,
                PrintPermission = true,
                ModifyDocumentPermission = true
            };
            pdfOptions.SecurityOptions = securityOptions;

            // Save the workbook as PDF/A‑3u with the configured options
            string outputPath = "SalesReport_PdfA3u.pdf";
            workbook.Save(outputPath, pdfOptions);

            Console.WriteLine($"PDF saved successfully to '{outputPath}' with PDF/A‑3u compliance and embedded XML metadata.");
        }
    }
}
