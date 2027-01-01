using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace DrawObjectBoundsValidation
{
    // Simple DTO to keep information about each drawn object
    public class DrawInfo
    {
        public DrawObjectEnum Type { get; set; }
        public float X { get; set; }
        public float Y { get; set; }
        public float Width { get; set; }
        public float Height { get; set; }
        public int PageIndex { get; set; }
        public int SheetIndex { get; set; }
    }

    // Custom handler that records every draw call made during rendering
    public class CaptureDrawObjectHandler : DrawObjectEventHandler
    {
        public List<DrawInfo> CapturedObjects { get; } = new List<DrawInfo>();

        public override void Draw(DrawObject drawObject, float x, float y, float width, float height)
        {
            // Record the information
            CapturedObjects.Add(new DrawInfo
            {
                Type = drawObject.Type,
                X = x,
                Y = y,
                Width = width,
                Height = height,
                PageIndex = drawObject.CurrentPage,
                SheetIndex = drawObject.SheetIndex
            });

            // Optional: output to console for visual inspection
            Console.WriteLine(
                $"[Page {drawObject.CurrentPage}] Draw {drawObject.Type} at ({x:F2}, {y:F2}) size {width:F2}x{height:F2}");
        }
    }

    class Program
    {
        // Approximate page size in points for A4 (default) – 1 point = 1/72 inch
        private const float A4WidthPoints = 595f;
        private const float A4HeightPoints = 842f;

        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook with data, formulas and a shape
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some cells
                sheet.Cells["A1"].PutValue("Header");
                sheet.Cells["A2"].PutValue("First line of text");
                sheet.Cells["A3"].PutValue("Second line of text");
                sheet.Cells["B2"].Formula = "=LEN(A2)"; // simple formula
                sheet.Cells["B3"].Formula = "=LEN(A3)";

                // Adjust column width to force a wider rendering area
                sheet.Cells.SetColumnWidth(0, 25);
                sheet.Cells.SetColumnWidth(1, 15);

                // Add a rectangle shape (topRow, top, leftColumn, left, height, width)
                Shape shape = sheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle,
                    topRow: 5,
                    top: 0,
                    leftColumn: 0,
                    left: 0,
                    height: 80,
                    width: 200);
                shape.Text = "Sample Shape";

                // -----------------------------------------------------------------
                // 2. Set up PDF save options with a custom DrawObjectEventHandler
                // -----------------------------------------------------------------
                var captureHandler = new CaptureDrawObjectHandler();

                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    OnePagePerSheet = false, // allow multiple pages if needed
                    DrawObjectEventHandler = captureHandler,
                    Compliance = PdfCompliance.PdfA1b // any compliance is fine for this demo
                };

                string outputPdfPath = "RenderedOutput.pdf";

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPdfPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook to PDF – this triggers the DrawObject events
                workbook.Save(outputPdfPath, pdfOptions);
                Console.WriteLine($"PDF saved to '{outputPdfPath}'.");

                // -----------------------------------------------------------------
                // 3. Validate captured bounds
                // -----------------------------------------------------------------
                ValidateCapturedBounds(captureHandler.CapturedObjects);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }

            Console.WriteLine("Validation completed. Press any key to exit.");
            Console.ReadKey();
        }

        private static void ValidateCapturedBounds(List<DrawInfo> drawInfos)
        {
            if (drawInfos == null || drawInfos.Count == 0)
            {
                throw new InvalidOperationException("No draw objects were captured during rendering.");
            }

            Console.WriteLine($"\nTotal captured draw objects: {drawInfos.Count}\n");

            foreach (var info in drawInfos)
            {
                // Basic sanity checks
                if (info.Width <= 0 || info.Height <= 0)
                {
                    throw new InvalidOperationException(
                        $"Invalid size for {info.Type} on page {info.PageIndex}: width={info.Width}, height={info.Height}");
                }

                if (info.X < 0 || info.Y < 0)
                {
                    throw new InvalidOperationException(
                        $"Negative position for {info.Type} on page {info.PageIndex}: x={info.X}, y={info.Y}");
                }

                // Ensure the object fits within the assumed page dimensions.
                // Aspose.Cells renders PDF using points (1/72 inch). The default page size is A4.
                if (info.X + info.Width > A4WidthPoints + 1e-3f ||
                    info.Y + info.Height > A4HeightPoints + 1e-3f)
                {
                    throw new InvalidOperationException(
                        $"Object {info.Type} exceeds page bounds on page {info.PageIndex}: " +
                        $"right={info.X + info.Width}, bottom={info.Y + info.Height}");
                }

                // Additional optional checks per object type
                if (info.Type == DrawObjectEnum.Cell)
                {
                    Console.WriteLine($"  Cell drawn on sheet {info.SheetIndex}, page {info.PageIndex}");
                }
                else if (info.Type == DrawObjectEnum.Image)
                {
                    Console.WriteLine($"  Image (e.g., shape) drawn on sheet {info.SheetIndex}, page {info.PageIndex}");
                }
                else
                {
                    Console.WriteLine($"  Other draw object type {info.Type} captured.");
                }
            }

            Console.WriteLine("All captured draw objects have valid bounds within the page size.");
        }
    }
}