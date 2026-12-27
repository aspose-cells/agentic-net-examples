using System;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace FontSettingsPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and add a supplementary Unicode character.
                //    Example character: 😀 (U+1F600) – GRINNING FACE emoji.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Put a string that contains a supplementary character into cell A1.
                // The string also contains some normal text to demonstrate mixed content.
                string mixedText = "Hello, world! 😀";
                sheet.Cells["A1"].PutValue(mixedText);

                // -----------------------------------------------------------------
                // 2. Set a Unicode‑capable default font for the workbook.
                // -----------------------------------------------------------------
                // This ensures that cells without an explicit font use a font that can render the emoji.
                workbook.DefaultStyle.Font.Name = "Arial Unicode MS";

                // -----------------------------------------------------------------
                // 3. Prepare PDF save options.
                //    Enable PDF/A-1b compliance to ensure the document is
                //    self‑contained and fonts are embedded where required.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Embed all fonts (including the Unicode font) to guarantee correct rendering.
                    EmbedStandardWindowsFonts = true,
                    // One page per worksheet makes the output easier to verify.
                    OnePagePerSheet = true,
                    // PDF/A-1b compliance forces full font embedding for non‑ASCII characters.
                    Compliance = PdfCompliance.PdfA1b
                };

                // -----------------------------------------------------------------
                // 4. Save the workbook as PDF.
                // -----------------------------------------------------------------
                string outputPdfPath = "SupplementaryCharactersDemo.pdf";

                // Save the workbook using the specified PDF options.
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPdfPath}'.");
                Console.WriteLine("Open the PDF and verify that the emoji (😀) is rendered correctly.");
            }
            catch (Exception ex)
            {
                // Any exception is printed to the console – no failures are hidden.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}