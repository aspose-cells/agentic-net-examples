using System;
using System.Collections;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace RenderXlsbToPdfWithAddIns
{
    // Custom handler to capture draw objects during PDF rendering.
    // This can be used to log or modify the rendering of interactive elements
    // such as hyperlinks, shapes, or embedded Office Add‑Ins.
    public class CustomDrawObjectHandler : DrawObjectEventHandler
    {
        public override void Draw(DrawObject drawObject, float x, float y, float width, float height)
        {
            // Log basic information about the object being rendered.
            Console.WriteLine($"[DrawObject] Type: {drawObject.Type}, Sheet: {drawObject.SheetIndex}, Page: {drawObject.CurrentPage + 1}/{drawObject.TotalPages}");
            Console.WriteLine($"               Bounds => X:{x}, Y:{y}, W:{width}, H:{height}");

            // If the object is a cell, we can inspect its value and style.
            if (drawObject.Type == DrawObjectEnum.Cell && drawObject.Cell != null)
            {
                Console.WriteLine($"   Cell: {drawObject.Cell.Name}, Value: {drawObject.Cell.StringValue}");
            }

            // If the object is an image (e.g., a shape or chart), you can access its raw bytes.
            if (drawObject.Type == DrawObjectEnum.Image && drawObject.ImageBytes != null)
            {
                Console.WriteLine($"   Image size: {drawObject.ImageBytes.Length} bytes");
            }
        }
    }

    class Program
    {
        /// <summary>
        /// Entry point.
        /// Usage: RenderXlsbToPdfWithAddIns.exe <input.xlsb> <output.pdf>
        /// </summary>
        static void Main(string[] args)
        {
            // Validate arguments.
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: RenderXlsbToPdfWithAddIns.exe <input.xlsb> <output.pdf>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists.
            try
            {
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the XLSB workbook.
                Workbook workbook = new Workbook(inputPath);

                // ------------------------------------------------------------
                // Prepare PDF save options.
                // ------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Preserve the original layout (one page per sheet is false by default).
                    OnePagePerSheet = false,

                    // Use PDF/A‑1b compliance – this is optional but demonstrates setting a property.
                    Compliance = PdfCompliance.PdfA1b,

                    // Attach the custom draw object handler to capture interactive elements.
                    DrawObjectEventHandler = new CustomDrawObjectHandler()
                };

                // ------------------------------------------------------------
                // Save the workbook as PDF.
                // ------------------------------------------------------------
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Successfully converted \"{Path.GetFileName(inputPath)}\" to PDF.");
                Console.WriteLine($"Output file: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output full exception details – never hide failures.
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}