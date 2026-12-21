// Title: Create gradient‑filled WordArt in Excel and export to an anti‑aliased PDF using Aspose.Cells for .NET
// Common Searches: how to add gradient WordArt to an Excel worksheet with Aspose.Cells C# | export WordArt shape to PDF with smooth edges using Aspose.Cells | Aspose.Cells PDF conversion preserving WordArt gradient fill | enable anti‑aliasing for shapes when saving workbook as PDF in C# | C# code to render WordArt with gradient fill in PDF via Aspose.Cells
// Tags: WordArt gradient shape Aspose.Cells | PDF export anti‑aliasing Aspose.Cells | PdfSaveOptions OnePagePerSheet C# | render Excel WordArt to PDF | gradient fill WordArt C#

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtPdfDemo
{
    // The example creates a new workbook, inserts a WordArt shape with a preset gradient style, configures PdfSaveOptions (including OnePagePerSheet), and saves the workbook as a PDF. Aspose.Cells renders the WordArt with anti‑aliasing, producing smooth, gradient‑filled graphics in the resulting PDF.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a WordArt shape with a preset style
                Shape wordArt = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Gradient WordArt",
                    2,   // top row index
                    10,  // top offset (pixels)
                    2,   // left column index
                    10,  // left offset (pixels)
                    100, // height (pixels)
                    400  // width (pixels)
                );

                // Set PDF save options (anti‑aliasing is handled internally)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true
                };

                // Save the workbook as PDF
                string outputPath = "WordArtGradient_AntiAliased.pdf";
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"PDF successfully saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
