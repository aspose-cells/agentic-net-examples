using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsAddInPdfConversion
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsAddInPdfConversion.exe <input.xlsx> <output.pdf>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Ensure the output directory exists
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
                Console.WriteLine($"Failed to prepare output directory: {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook (may contain Office Add‑Ins / interactive controls)
                Workbook workbook = new Workbook(inputPath);

                // Configure PDF save options
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Keep each worksheet on a single page if desired (false allows multi‑page sheets)
                    OnePagePerSheet = false,

                    // Example: set PDF/A compliance if required
                    // Compliance = PdfCompliance.PdfA1b
                };

                // Attach a custom draw object handler (optional, useful for debugging)
                pdfOptions.DrawObjectEventHandler = new ControlRenderHandler();

                // Save the workbook as PDF
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Conversion successful. PDF saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during conversion: {ex.Message}");
            }
        }

        /// <summary>
        /// Custom handler that receives callbacks for each drawn object during PDF rendering.
        /// It logs information about cells, shapes, and images – useful for confirming that
        /// Office Add‑In controls are being processed.
        /// </summary>
        private class ControlRenderHandler : DrawObjectEventHandler
        {
            public override void Draw(DrawObject drawObject, float x, float y, float width, float height)
            {
                // Basic information about the drawn object
                string objectInfo = $"Type: {drawObject.Type}, Sheet: {drawObject.SheetIndex}, " +
                                    $"Page: {drawObject.CurrentPage}/{drawObject.TotalPages}, " +
                                    $"Bounds: ({x}, {y}, {width}, {height})";

                // If the object is an image that originates from a shape (e.g., an ActiveX control)
                if (drawObject.Type == DrawObjectEnum.Image && drawObject.Shape != null)
                {
                    objectInfo += $", Shape Name: {drawObject.Shape.Name}";
                }

                Console.WriteLine(objectInfo);
            }
        }
    }
}