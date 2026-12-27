using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WordArtGradientPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPdf = "WordArtGradient.pdf";

            try
            {
                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // 2. Add a WordArt shape
                // Parameters: style, text, topRow, top, leftColumn, left, height, width
                Shape wordArt = sheet.Shapes.AddWordArt(
                    PresetWordArtStyle.WordArtStyle1,
                    "Gradient WordArt",
                    2,          // top row index
                    10,         // top offset (pixels)
                    2,          // left column index
                    10,         // left offset (pixels)
                    100,        // height (pixels)
                    400);       // width (pixels)

                // 3. Rotate the WordArt shape (visual rotation)
                wordArt.RotationAngle = 30f; // rotate 30 degrees

                // 4. Apply a linear two‑color gradient fill with a custom angle (45 degrees)
                // Use GradientStyleType enum for the gradient style
                wordArt.Fill.SetTwoColorGradient(
                    Color.LightBlue,
                    Color.DarkBlue,
                    GradientStyleType.Horizontal,
                    45);

                // 5. Prepare PDF save options (optional customizations)
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = true,
                    Compliance = PdfCompliance.PdfA1b
                };

                // 6. Save the workbook as PDF
                workbook.Save(outputPdf, pdfOptions);

                Console.WriteLine($"PDF successfully created: {outputPdf}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while creating the PDF:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}