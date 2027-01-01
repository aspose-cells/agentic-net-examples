using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.WebExtensions;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace RenderOfficeAddInsPdfDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                const string workbookPath = "AddInDemo.xlsx";
                const string pdfPath = "AddInDemo.pdf";

                // Ensure the workbook with an Office Add‑In exists.
                if (!File.Exists(workbookPath))
                {
                    CreateWorkbookWithWebExtension(workbookPath);
                    Console.WriteLine($"Created sample workbook \"{workbookPath}\" containing a WebExtension.");
                }

                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Prepare PDF save options with default settings.
                // Default behavior renders Office Add‑Ins; no explicit property is required.
                PdfSaveOptions pdfOptions = new PdfSaveOptions();

                // Save the workbook as PDF.
                workbook.Save(pdfPath, pdfOptions);
                Console.WriteLine($"Workbook successfully converted to PDF with Office Add‑Ins rendered: \"{pdfPath}\"");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the conversion process:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Creates a simple workbook that contains a WebExtension (Office Add‑In) example.
        /// The workbook will have a shape linked to the WebExtension so that the add‑in is visible
        /// when the file is opened in Excel and can be rendered during PDF conversion.
        /// </summary>
        /// <param name="path">File path where the workbook will be saved.</param>
        private static void CreateWorkbookWithWebExtension(string path)
        {
            try
            {
                // Create a new workbook.
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];

                // Add some sample data.
                ws.Cells["A1"].PutValue("Office Add‑In Demo");
                ws.Cells["A2"].PutValue("This workbook contains a WebExtension.");

                // Add a WebExtension (e.g., a YouTube video embed).
                WebExtensionCollection webExts = wb.Worksheets.WebExtensions;
                int extIndex = webExts.Add(); // Add a new WebExtension entry.
                WebExtension webExt = webExts[extIndex];
                webExt.Reference.Id = "youtube";
                webExt.Reference.StoreName = "YouTube";
                webExt.Properties.Add("videoUrl", "https://www.youtube.com/watch?v=dQw4w9WgXcQ");

                // Add a shape that hosts the WebExtension.
                ShapeCollection shapes = ws.Shapes;
                // Parameters: type, upper left row, upper left column, top offset, left offset, height, width
                Shape shape = shapes.AddShape(MsoDrawingType.WebExtension, 2, 0, 0, 0, 300, 400);
                // Cast to WebExtensionShape to assign the WebExtension.
                if (shape is WebExtensionShape webShape)
                {
                    webShape.WebExtension = webExt;
                }

                // Save the workbook.
                wb.Save(path, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.WriteLine("Failed to create workbook with WebExtension:");
                Console.WriteLine(ex.Message);
                throw;
            }
        }
    }
}