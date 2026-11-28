// Title: Capture draw object types and bounding rectangles during PDF export with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# how to log each DrawObject type while saving a workbook to PDF | Retrieve shape and chart bounds during PDF conversion using DrawObjectEventHandler | Subscribe to DrawObjectEventHandler to get cell information from drawn objects in PDF rendering | Capture image byte length from draw objects when exporting Excel to PDF with Aspose.Cells | Custom handler for DrawObject events to debug PDF rendering in Aspose.Cells .NET
// Tags: DrawObjectEventHandler PDF export | log draw object bounds Aspose.Cells | shape draw events during PDF conversion | chart draw object handling C# | extract cell data from draw objects | image bytes from draw objects Aspose.Cells | custom draw object handler .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Charts; // Required for ChartType and Chart classes

namespace DrawObjectEventDemo
{
    // Custom handler that captures the type of each drawn object and its bounds.
    // Demonstrates how to subscribe to DrawObjectEventHandler in Aspose.Cells for .NET to capture each drawn object's type, bounding rectangle, and related cell, shape, or image details while saving a workbook to PDF.
    public class CustomDrawObjectHandler : DrawObjectEventHandler
    {
        // This method is invoked by the rendering engine for every draw object.
        public override void Draw(DrawObject drawObject, float x, float y, float width, float height)
        {
            // Output the object type and its bounding rectangle.
            Console.WriteLine($"[DrawObject] Type: {drawObject.Type}, Bounds: X={x}, Y={y}, Width={width}, Height={height}");

            // Additional optional information.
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
                Console.WriteLine($"    Image bytes length: {drawObject.ImageBytes.Length}");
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
                // 1. Create a workbook and populate it with sample data.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add some text and numeric data.
                sheet.Cells["A1"].PutValue("Aspose.Cells");
                sheet.Cells["B1"].PutValue(12345);
                sheet.Cells["A2"].Formula = "=A1 & \" - Sample\"";

                // Add a rectangle shape to generate shape draw events.
                // Use positional arguments to match the overload signature.
                Aspose.Cells.Drawing.Shape rect = sheet.Shapes.AddShape(
                    Aspose.Cells.Drawing.MsoDrawingType.Rectangle,
                    5,   // upperLeftRow
                    0,   // upperLeftColumn
                    5,   // top
                    0,   // left
                    150, // width
                    80   // height
                );
                rect.Text = "Demo Shape";

                // Add a simple chart to generate chart image draw events.
                int chartIndex = sheet.Charts.Add(ChartType.Column, 15, 0, 25, 5);
                Chart chart = sheet.Charts[chartIndex];
                chart.NSeries.Add("B1:B2", true);
                chart.NSeries.CategoryData = "A1:A2";

                // -----------------------------------------------------------------
                // 2. Configure PDF save options with the custom DrawObject handler.
                // -----------------------------------------------------------------
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Ensure the handler is attached.
                    DrawObjectEventHandler = new CustomDrawObjectHandler(),

                    // Optional: one page per sheet for easier verification.
                    OnePagePerSheet = true
                };

                // -----------------------------------------------------------------
                // 3. Save the workbook to PDF. The handler will be invoked during this step.
                // -----------------------------------------------------------------
                string outputPdfPath = Path.Combine(Directory.GetCurrentDirectory(), "DrawObjectDemo.pdf");
                workbook.Save(outputPdfPath, pdfOptions);

                Console.WriteLine($"PDF saved successfully to: {outputPdfPath}");
            }
            catch (Exception ex)
            {
                // Any exception will be printed to the console – no hidden failures.
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
