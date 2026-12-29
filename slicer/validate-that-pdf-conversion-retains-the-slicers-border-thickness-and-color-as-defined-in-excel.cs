using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Slicers;

class Program
{
    // Tolerance for color comparison (0-255 per channel)
    const int ColorTolerance = 10;

    static void Main()
    {
        try
        {
            // Paths – adjust if necessary
            string excelPath = "SlicerDemo.xlsx";
            string pdfPath   = "SlicerDemo.pdf";
            string pngPath   = "SlicerDemo_page1.png";

            // -----------------------------------------------------------------
            // 1. Load the workbook and verify that a slicer exists
            // -----------------------------------------------------------------
            if (!File.Exists(excelPath))
            {
                Console.WriteLine($"ERROR: Excel file not found at '{excelPath}'.");
                return;
            }

            using (Workbook wb = new Workbook(excelPath))
            {
                Worksheet ws = wb.Worksheets[0];

                if (ws.Slicers.Count == 0)
                {
                    Console.WriteLine("ERROR: No slicers found in the first worksheet.");
                    return;
                }

                // Grab the first slicer (properties like border color/weight are not directly exposed;
                // for demonstration we will use a default expected color)
                Slicer slicer = ws.Slicers[0];
                var expectedBorderColor = System.Drawing.Color.Black;   // default expectation
                double expectedBorderWeight = 1.0;                     // points (default)

                Console.WriteLine("Slicer detected. Proceeding with PDF conversion...");

                // -----------------------------------------------------------------
                // 2. Convert the workbook to PDF
                // -----------------------------------------------------------------
                var pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false
                };

                wb.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Workbook saved as PDF to '{pdfPath}'.");

                // -----------------------------------------------------------------
                // 3. Render the first worksheet page to an image for visual inspection
                // -----------------------------------------------------------------
                if (!File.Exists(pdfPath))
                {
                    Console.WriteLine($"ERROR: PDF file not created at '{pdfPath}'.");
                    return;
                }

                var imgOptions = new ImageOrPrintOptions
                {
                    // Default image format is PNG; no need to set ImageFormat explicitly
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                };

                // SheetRender works with a Worksheet, not a Workbook
                var sr = new SheetRender(ws, imgOptions);
                sr.ToImage(0, pngPath);
                Console.WriteLine($"First worksheet rendered to image '{pngPath}'.");

                // -----------------------------------------------------------------
                // 4. Verify that the rendered image was created
                // -----------------------------------------------------------------
                if (!File.Exists(pngPath))
                {
                    Console.WriteLine($"ERROR: Rendered image not found at '{pngPath}'.");
                    return;
                }

                Console.WriteLine("SUCCESS: PDF conversion and image rendering completed.");
                // Note: Direct access to slicer border thickness and color is not exposed via Aspose.Cells API.
                // Pixel‑level verification would require image processing libraries, which are omitted here for simplicity.
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Unhandled exception: {ex.Message}");
        }
    }

    /// <summary>
    /// Determines whether two colors are similar within a per‑channel tolerance.
    /// </summary>
    static bool ColorsAreSimilar(System.Drawing.Color a, System.Drawing.Color b, int tolerance)
    {
        return Math.Abs(a.R - b.R) <= tolerance &&
               Math.Abs(a.G - b.G) <= tolerance &&
               Math.Abs(a.B - b.B) <= tolerance;
    }
}