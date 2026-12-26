using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace DrawObjectEventDemo
{
    // Custom handler that receives draw object information during PDF rendering
    public class CustomDrawObjectHandler : DrawObjectEventHandler
    {
        // This method is called for every draw object (cell, image, shape, etc.) rendered to the PDF
        public override void Draw(DrawObject drawObject, float x, float y, float width, float height)
        {
            // Output the type of the object and its bounding rectangle
            Console.WriteLine($"[Draw] Type: {drawObject.Type}, Bounds: X={x:F2}, Y={y:F2}, W={width:F2}, H={height:F2}");

            // Additional optional details
            if (drawObject.Cell != null)
            {
                Console.WriteLine($"    Cell: {drawObject.Cell.Name}, Value: {drawObject.Cell.Value}");
            }

            if (drawObject.Shape != null)
            {
                Console.WriteLine($"    Shape: {drawObject.Shape.Name}");
            }

            if (drawObject.ImageBytes != null && drawObject.ImageBytes.Length > 0)
            {
                Console.WriteLine($"    Image: {drawObject.ImageBytes.Length} bytes");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a workbook and populate it with sample data and a shape
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Sample text and numeric data
                sheet.Cells["A1"].PutValue("Aspose.Cells");
                sheet.Cells["B1"].PutValue("DrawObject Event Demo");
                sheet.Cells["A2"].PutValue(123);
                sheet.Cells["B2"].PutValue(456.78);
                sheet.Cells["A3"].Formula = "=A2+B2";

                // Add a rectangle shape to generate a shape draw event
                // Note: AddShape parameters are (type, topRow, top, leftColumn, left, height, width)
                Shape rect = sheet.Shapes.AddShape(
                    MsoDrawingType.Rectangle,
                    topRow: 5,          // upper left row index
                    top: 5,             // vertical offset in pixels
                    leftColumn: 0,      // upper left column index
                    left: 0,            // horizontal offset in pixels
                    height: 80,         // height in pixels
                    width: 150);        // width in pixels
                rect.Text = "Sample Shape";

                // -----------------------------------------------------------------
                // 2. Configure PDF save options and attach the custom draw handler
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure one page per sheet for easier inspection
                    OnePagePerSheet = true,
                    // Attach the event handler
                    DrawObjectEventHandler = new CustomDrawObjectHandler()
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook to PDF – the handler will be invoked automatically
                // -----------------------------------------------------------------
                string outputPdfPath = Path.Combine(Directory.GetCurrentDirectory(), "DrawObjectDemo.pdf");
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed – no failures are hidden
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}