// Title: Convert an Excel workbook to a 24‑bit TIFF image with LZW compression and 300 dpi using Aspose.Cells for .NET (C#)
// Common Searches: c# convert excel workbook to 24-bit tiff with Aspose.Cells | how to set ImageOrPrintOptions TiffColorDepth to Format24bpp in Aspose.Cells | export each worksheet as a separate page in a multi‑page TIFF using Aspose.Cells | Aspose.Cells TIFF export with LZW compression and 300 dpi resolution
// Tags: Aspose.Cells 24-bit TIFF export | ImageOrPrintOptions TiffColorDepth Format24bpp | WorkbookRender multi-page TIFF generation | LZW compression Aspose.Cells TIFF | 300 dpi Excel to TIFF conversion C# | OnePagePerSheet worksheet rendering

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsTiff24BitDemo
{
    // The sample loads or creates an Excel workbook, configures ImageOrPrintOptions for TIFF output with 24‑bit color depth, LZW compression, and 300 dpi resolution, and uses WorkbookRender to produce a multi‑page TIFF file where each worksheet is rendered as a separate page.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Load workbook from argument if it exists; otherwise create a sample workbook.
                Workbook workbook;
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    Console.WriteLine($"Loading workbook from \"{args[0]}\"...");
                    workbook = new Workbook(args[0]);
                }
                else
                {
                    Console.WriteLine("No valid input file supplied. Creating a sample workbook...");
                    workbook = CreateSampleWorkbook();
                }

                // Set image rendering options for 24‑bit TIFF.
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW,
                    TiffColorDepth = ColorDepth.Format24bpp,
                    HorizontalResolution = 300,
                    VerticalResolution = 300,
                    OnePagePerSheet = true // Render each sheet as a separate page.
                };

                // Ensure output directory exists.
                string outputPath = "Workbook_24bit.tiff";
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Render the workbook to a multi‑page TIFF file.
                WorkbookRender renderer = null;
                try
                {
                    renderer = new WorkbookRender(workbook, options);
                    Console.WriteLine($"Rendering workbook to \"{outputPath}\" with 24‑bit color depth...");
                    renderer.ToImage(outputPath);
                    Console.WriteLine("TIFF conversion completed successfully.");
                }
                catch (Exception renderEx)
                {
                    Console.Error.WriteLine($"Error during rendering: {renderEx.Message}");
                    Console.Error.WriteLine(renderEx.StackTrace);
                }
                finally
                {
                    // Dispose renderer if it implements IDisposable (it has a Dispose method).
                    renderer?.Dispose();
                }
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Unexpected error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static Workbook CreateSampleWorkbook()
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Header
            ws.Cells["A1"].PutValue("24‑bit TIFF Conversion Demo");
            Style headerStyle = wb.CreateStyle();
            headerStyle.Font.Name = "Arial";
            headerStyle.Font.Size = 14;
            headerStyle.Font.IsBold = true;
            headerStyle.ForegroundColor = Color.LightBlue;
            headerStyle.Pattern = BackgroundType.Solid;
            ws.Cells["A1"].SetStyle(headerStyle);

            // Sample data
            for (int row = 2; row <= 10; row++)
            {
                ws.Cells[row - 1, 0].PutValue($"Item {row - 1}");
                ws.Cells[row - 1, 1].PutValue(row * 10);
                ws.Cells[row - 1, 2].PutValue(DateTime.Now.AddDays(row - 1).ToShortDateString());

                // Apply a simple style to make the image more colorful
                Style dataStyle = wb.CreateStyle();
                dataStyle.Font.Color = Color.FromArgb(255, (row * 20) % 256, (row * 40) % 256, (row * 60) % 256);
                ws.Cells[row - 1, 0].SetStyle(dataStyle);
            }

            // Adjust column widths
            ws.AutoFitColumns();

            return wb;
        }
    }
}
