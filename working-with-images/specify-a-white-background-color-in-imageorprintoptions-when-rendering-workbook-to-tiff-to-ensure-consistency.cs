// Title: Render an Excel workbook to a multi‑page TIFF with a solid white background using Aspose.Cells ImageOrPrintOptions in C#
// Common Searches: C# Aspose.Cells how to export Excel to TIFF with white background | set Transparent property false in ImageOrPrintOptions for TIFF rendering Aspose.Cells | Aspose.Cells render workbook to multi‑page TIFF using LZW compression C# | configure TIFF resolution and 24‑bit color depth with Aspose.Cells ImageOrPrintOptions | create sample workbook and save as TIFF with white background using Aspose.Cells C#
// Tags: ImageOrPrintOptions white background TIFF | Aspose.Cells TIFF LZW compression | C# multi-page TIFF rendering | configure TIFF resolution Aspose.Cells | Transparent property false Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;
using System.Drawing;

namespace AsposeCellsTiffWhiteBackground
{
    // The example loads an existing Excel file or creates a sample workbook, then sets up ImageOrPrintOptions with ImageType = TIFF, Transparent = false (white background), LZW compression, 300 dpi resolution, and 24‑bit color depth before rendering the entire workbook to a single multi‑page TIFF file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output files
            string inputPath = "input.xlsx";
            string outputPath = "output.tiff";

            try
            {
                // Load an existing workbook if it exists; otherwise create a sample workbook
                Workbook workbook;
                if (File.Exists(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found. Creating a sample workbook.");
                    workbook = CreateSampleWorkbook();
                }

                // Configure ImageOrPrintOptions for TIFF rendering with a white background
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    // Set the output format to TIFF
                    ImageType = ImageType.Tiff,

                    // Use a lossless compression (LZW) – you can change this as needed
                    TiffCompression = TiffCompression.CompressionLZW,

                    // Ensure the background is not transparent (white by default)
                    Transparent = false,

                    // Optional: set a higher resolution for better quality
                    HorizontalResolution = 300,
                    VerticalResolution = 300,

                    // Optional: set color depth (24‑bit for full color)
                    TiffColorDepth = ColorDepth.Format24bpp
                };

                // Render the entire workbook to a single multi‑page TIFF file
                Console.WriteLine("Rendering workbook to TIFF with white background...");
                WorkbookRender renderer = new WorkbookRender(workbook, options);
                renderer.ToImage(outputPath);

                Console.WriteLine($"TIFF file successfully created at \"{Path.GetFullPath(outputPath)}\".");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <returns>A populated Workbook instance.</returns>
        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Populate some sample data
            ws.Cells["A1"].PutValue("Product");
            ws.Cells["B1"].PutValue("Quantity");
            ws.Cells["C1"].PutValue("Price");
            ws.Cells["A2"].PutValue("Apple");
            ws.Cells["B2"].PutValue(120);
            ws.Cells["C2"].PutValue(0.5);
            ws.Cells["A3"].PutValue("Banana");
            ws.Cells["B3"].PutValue(85);
            ws.Cells["C3"].PutValue(0.3);
            ws.Cells["A4"].PutValue("Cherry");
            ws.Cells["B4"].PutValue(60);
            ws.Cells["C4"].PutValue(1.2);

            // Add a total row with a formula
            ws.Cells["A5"].PutValue("Total");
            ws.Cells["B5"].Formula = "SUM(B2:B4)";
            ws.Cells["C5"].Formula = "SUMPRODUCT(B2:B4, C2:C4)";

            // Apply simple styling
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightGray;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells.CreateRange("A1:C1").ApplyStyle(headerStyle, new StyleFlag { FontBold = true, CellShading = true });

            // Recalculate formulas so that totals are populated
            wb.CalculateFormula();

            return wb;
        }
    }
}
