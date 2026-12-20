// Title: How to capture draw object type, bounds, and related cell/shape data using a custom DrawObjectEventHandler during PDF export with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# retrieve draw object bounds in DrawObjectEventHandler during PDF save | log cell name and value from DrawObject callback while exporting workbook to PDF | access image bytes and shape information in Aspose.Cells DrawObjectEventHandler | custom DrawObjectEventHandler example for extracting chart details during PDF rendering | use PdfSaveOptions.DrawObjectEventHandler to monitor rendering of worksheets in C#
// Tags: PDF rendering draw object handler Aspose.Cells | capture draw object dimensions Aspose.Cells C# | log cell name and value in draw callback | access image bytes in Aspose.Cells draw event | retrieve shape metadata during PDF export | Aspose.Cells PdfSaveOptions custom draw handler

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;
using Aspose.Cells.Charts;

namespace DrawObjectEventHandlerDemo
{
    // Custom handler that receives each draw object during rendering
    // The example defines a CustomDrawObjectHandler that overrides the Draw method of Aspose.Cells' DrawObjectEventHandler. During PDF generation, the handler receives each rendered object—cells, images, shapes, charts—and writes its type, sheet index, page number, and positional bounds to the console. It also logs cell names and values, image byte sizes, and shape names/types when available. The handler is attached to PdfSaveOptions.DrawObjectEventHandler, and the workbook is saved as a PDF, triggering the callback for every draw object.
    public class CustomDrawObjectHandler : DrawObjectEventHandler
    {
        // This method is called for every object that Aspose.Cells renders (cells, images, shapes, charts, etc.)
        public override void Draw(DrawObject drawObject, float x, float y, float width, float height)
        {
            // Basic bound information
            Console.WriteLine($"[Draw] Type: {drawObject.Type}, SheetIndex: {drawObject.SheetIndex}, Page: {drawObject.CurrentPage + 1}/{drawObject.TotalPages}");
            Console.WriteLine($"       Bounds => X:{x}, Y:{y}, Width:{width}, Height:{height}");

            // Additional details depending on the object type
            switch (drawObject.Type)
            {
                case DrawObjectEnum.Cell:
                    if (drawObject.Cell != null)
                    {
                        Console.WriteLine($"       Cell => Name: {drawObject.Cell.Name}, Value: {drawObject.Cell.Value}");
                    }
                    break;

                case DrawObjectEnum.Image:
                    if (drawObject.ImageBytes != null && drawObject.ImageBytes.Length > 0)
                    {
                        Console.WriteLine($"       Image => Size: {drawObject.ImageBytes.Length} bytes");
                    }

                    // Shapes are rendered as images; if a shape object is attached, display its info
                    if (drawObject.Shape != null)
                    {
                        Console.WriteLine($"       Shape => Name: {drawObject.Shape.Name}, Type: {drawObject.Shape.Type}");
                    }
                    break;

                default:
                    // For other types (e.g., Chart) you can add more handling here
                    break;
            }

            // Separator for readability
            Console.WriteLine(new string('-', 60));
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Prepare a workbook with some content (cells, a shape, a chart)
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate cells
                sheet.Cells["A1"].PutValue("Hello");
                sheet.Cells["A2"].PutValue("World");
                sheet.Cells["A3"].Formula = "=A1 & \" \" & A2";

                // Add a rectangle shape
                Shape rect = sheet.Shapes.AddShape(MsoDrawingType.Rectangle, 5, 0, 5, 0, 120, 60);
                rect.Text = "Sample Shape";

                // Add a simple column chart
                int chartIdx = sheet.Charts.Add(ChartType.Column, 10, 0, 20, 10);
                Chart chart = sheet.Charts[chartIdx];
                chart.NSeries.Add("A1:A3", true);
                chart.Title.Text = "Demo Chart";

                // ---------------------------------------------------------------
                // 2. Configure rendering options and attach the custom handler
                // ---------------------------------------------------------------
                // We'll render to PDF because it triggers the DrawObjectEventHandler for all objects.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Assign our custom handler
                    DrawObjectEventHandler = new CustomDrawObjectHandler(),

                    // Optional: make the PDF a single page per sheet for easier reading
                    OnePagePerSheet = true
                };

                // Determine output path (in the same folder as the executable)
                string outputPath = Path.Combine(Environment.CurrentDirectory, "DrawObjectDemo.pdf");

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // ---------------------------------------------------------------
                // 3. Save the workbook – this will invoke the Draw method for each object
                // ---------------------------------------------------------------
                workbook.Save(outputPath, pdfOptions);

                Console.WriteLine($"Workbook successfully saved to: {outputPath}");
                Console.WriteLine("Rendering completed. Review the console output for draw object details.");
            }
            catch (Exception ex)
            {
                // Any unexpected error will be reported here – do not hide failures.
                Console.Error.WriteLine("An error occurred during processing:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
