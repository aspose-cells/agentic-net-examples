using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace RenderAddInToPdf
{
    // Custom handler to capture draw objects during PDF rendering.
    // This ensures that UI elements such as shapes, buttons, and other
    // Office Add‑In visual components are processed and rendered.
    public class AddInDrawObjectHandler : DrawObjectEventHandler
    {
        public override void Draw(DrawObject drawObject, float x, float y, float width, float height)
        {
            // Log basic information – useful for debugging.
            Console.WriteLine($"DrawObject Type: {drawObject.Type}, Sheet: {drawObject.SheetIndex}, Page: {drawObject.CurrentPage}/{drawObject.TotalPages}");
            Console.WriteLine($"Bounds => X:{x}, Y:{y}, W:{width}, H:{height}");

            // If the object is an image (e.g., a shape rendered as an image), inspect its properties.
            if (drawObject.Type == DrawObjectEnum.Image && drawObject.Shape != null)
            {
                Console.WriteLine($"  Shape Name: {drawObject.Shape.Name}, Type: {drawObject.Shape.Type}");
                // Shape text can be accessed directly; auto‑size handling is not required here.
                if (!string.IsNullOrEmpty(drawObject.Shape.Text))
                {
                    Console.WriteLine($"  Shape Text: {drawObject.Shape.Text}");
                }
            }

            // If the object is a cell, log its address and value.
            if (drawObject.Type == DrawObjectEnum.Cell && drawObject.Cell != null)
            {
                Console.WriteLine($"  Cell: {drawObject.Cell.Name}, Value: {drawObject.Cell.Value}");
            }
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Input XLSM workbook containing macros and Office Add‑Ins.
            // Adjust the path as needed; the file must exist.
            string inputFile = "SampleAddInWorkbook.xlsm";

            // Output PDF file path.
            string outputFile = "RenderedAddInWorkbook.pdf";

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file '{inputFile}' not found.");
                return;
            }

            try
            {
                // Load the workbook. Aspose.Cells automatically loads macros,
                // but they are not executed – only visual UI elements are rendered.
                Workbook workbook = new Workbook(inputFile);

                // Ensure that any shape containing text is set to auto‑size where possible.
                // The TextFrame property may not be available in all versions; therefore,
                // we simply ensure the shape's text is retained.
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    foreach (Shape shape in ws.Shapes)
                    {
                        // If the shape has a text frame (available in newer versions), enable auto‑size.
                        // Guard against missing property using reflection to keep compatibility.
                        var textFrameProp = typeof(Shape).GetProperty("TextFrame");
                        if (textFrameProp != null)
                        {
                            var textFrame = textFrameProp.GetValue(shape);
                            if (textFrame != null)
                            {
                                var autoSizeProp = textFrame.GetType().GetProperty("AutoSize");
                                if (autoSizeProp != null && autoSizeProp.CanWrite)
                                {
                                    autoSizeProp.SetValue(textFrame, true);
                                }
                            }
                        }
                    }
                }

                // Configure PDF save options.
                PdfSaveOptions pdfOptions = new PdfSaveOptions
                {
                    // Render each worksheet on separate pages (optional).
                    OnePagePerSheet = false,

                    // Attach the custom draw object handler to capture UI elements.
                    DrawObjectEventHandler = new AddInDrawObjectHandler()
                };

                // Save the workbook as PDF while preserving the visual representation
                // of Office Add‑In UI components.
                workbook.Save(outputFile, pdfOptions);

                Console.WriteLine($"Successfully rendered '{inputFile}' to PDF as '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}