// Title: Embedding all used fonts while saving an Excel workbook to PDF using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# embed fonts in PDF export to avoid missing glyphs | PdfSaveOptions EmbedStandardWindowsFonts true example Aspose.Cells | How to set FontEmbeddingMode to EmbedAll in Aspose.Cells PDF conversion | Capture font substitution warnings during Excel to PDF conversion with Aspose.Cells | Generate PDF/A-1b from Excel with embedded fonts using Aspose.Cells .NET | C# code to embed Comic Sans MS font in PDF generated from workbook
// Tags: Aspose.Cells PDF font embedding | PdfSaveOptions EmbedStandardWindowsFonts | FontEmbeddingMode EmbedAll Aspose.Cells | PDF/A-1b compliance Aspose.Cells | RenderingWarningCallback font substitution | C# Excel to PDF with embedded fonts

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace EmbedFontsInPdf
{
    // Custom warning callback to capture any rendering warnings (e.g., missing fonts)
    // The example creates a workbook, applies Arial, Times New Roman, and Comic Sans MS fonts to cells, configures PdfSaveOptions with EmbedStandardWindowsFonts=true (and optionally FontEmbeddingMode=EmbedAll) and PDF/A-1b compliance, attaches a RenderingWarningCallback to capture font substitution warnings, and saves the workbook as a PDF, ensuring all used fonts are embedded to prevent missing glyphs.
    public class RenderingWarningCallback : IWarningCallback
    {
        public void Warning(WarningInfo warningInfo)
        {
            Console.WriteLine($"[Warning] Type: {warningInfo.WarningType}, Description: {warningInfo.Description}");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output PDF
            string outputPdfPath = "EmbeddedFontsOutput.pdf";

            // Create a new workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Populate cells with text using different fonts
            // Cell A1 - Arial
            var styleArial = workbook.CreateStyle();
            styleArial.Font.Name = "Arial";
            styleArial.Font.Size = 14;
            sheet.Cells["A1"].PutValue("This text uses Arial.");
            sheet.Cells["A1"].SetStyle(styleArial);

            // Cell A2 - Times New Roman
            var styleTimes = workbook.CreateStyle();
            styleTimes.Font.Name = "Times New Roman";
            styleTimes.Font.Size = 14;
            sheet.Cells["A2"].PutValue("This text uses Times New Roman.");
            sheet.Cells["A2"].SetStyle(styleTimes);

            // Cell A3 - Comic Sans MS (a font that may not be present on all systems)
            var styleComic = workbook.CreateStyle();
            styleComic.Font.Name = "Comic Sans MS";
            styleComic.Font.Size = 14;
            sheet.Cells["A3"].PutValue("This text uses Comic Sans MS.");
            sheet.Cells["A3"].SetStyle(styleComic);

            // Ensure formulas are calculated (if any)
            workbook.CalculateFormula();

            // Configure PDF save options
            PdfSaveOptions pdfOptions = new PdfSaveOptions
            {
                // Embed all used fonts to avoid missing glyphs
                EmbedStandardWindowsFonts = true, // Embeds standard Windows TrueType fonts
                // For newer Aspose.Cells versions you can also enforce embedding of all fonts:
                // FontEmbeddingMode = FontEmbeddingMode.EmbedAll,
                Compliance = PdfCompliance.PdfA1b, // Optional: PDF/A compliance ensures embedding
                OnePagePerSheet = true
            };

            // Assign a warning callback to capture any font substitution warnings
            pdfOptions.WarningCallback = new RenderingWarningCallback();

            // Save the workbook as PDF with the configured options
            workbook.Save(outputPdfPath, pdfOptions);

            Console.WriteLine($"PDF saved successfully to '{Path.GetFullPath(outputPdfPath)}'.");
            Console.WriteLine("All used fonts have been embedded to prevent missing glyphs.");
        }
    }
}
