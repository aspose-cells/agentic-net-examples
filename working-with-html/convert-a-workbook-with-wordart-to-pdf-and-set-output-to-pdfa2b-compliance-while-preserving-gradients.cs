// Title: Convert an Excel workbook containing WordArt to PDF/A‑2b with gradient preservation using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# convert Excel workbook with WordArt to PDF/A-2b preserving gradient fill | How to keep WordArt gradient colors when exporting Excel to PDF/A-2b with Aspose.Cells | C# PdfSaveOptions set PDF/A-2b compliance and embed fonts in Aspose.Cells | Create a sample Excel file with WordArt and save as PDF/A-2b using Aspose.Cells .NET | Preserve visual fidelity of WordArt gradients in PDF/A-2b output with Aspose.Cells
// Tags: Aspose.Cells PDF/A-2b export | WordArt gradient retention in PDF | PdfSaveOptions compliance setting | embed standard Windows fonts Aspose.Cells | C# Excel to PDF/A-2b conversion

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtToPdfA2b
{
    // The example loads (or creates) an Excel workbook that includes a WordArt shape with a gradient, configures PdfSaveOptions for PDF/A‑2b compliance and font embedding, and saves the workbook as a PDF/A‑2b file while retaining the gradient appearance.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputPath = "WordArtWorkbook.xlsx";
            string outputPath = "WordArtWorkbook_PdfA2b.pdf";

            try
            {
                // -----------------------------------------------------------------
                // 1. Load the workbook (or create one if the file does not exist)
                // -----------------------------------------------------------------
                Workbook workbook;
                if (System.IO.File.Exists(inputPath))
                {
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    // Create a sample workbook with a WordArt shape that contains a gradient
                    workbook = new Workbook();
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Sample";

                    // Add a WordArt shape
                    Shape wordArt = sheet.Shapes.AddWordArt(
                        PresetWordArtStyle.WordArtStyle1,   // preset style (includes gradient)
                        "Aspose.Cells WordArt",            // text
                        2,  // top row
                        20, // top offset (pixels)
                        2,  // left column
                        20, // left offset (pixels)
                        100, // height (pixels)
                        400  // width (pixels)
                    );

                    // Optionally modify the gradient fill (demonstrates that gradients are kept)
                    // The preset style already contains a gradient; further customization can be done via
                    // wordArt.TextEffectFormat.FillFormat.GradientColorType etc., but the default works.
                    workbook.Save(inputPath, SaveFormat.Xlsx);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // ---------------------------------------------------------------
                // 2. Configure PDF save options for PDF/A‑2b compliance
                // ---------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Set PDF/A‑2b compliance
                    Compliance = PdfCompliance.PdfA2b,

                    // Preserve visual fidelity (gradients, fonts, etc.)
                    EmbedStandardWindowsFonts = true,   // embed fonts for ASCII range
                    OnePagePerSheet = false,            // keep original layout
                    // The default rendering engine keeps gradients; no extra flag required.
                };

                // ---------------------------------------------------------------
                // 3. Save the workbook as PDF/A‑2b
                // ---------------------------------------------------------------
                workbook.Save(outputPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF/A‑2b at '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during conversion:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
