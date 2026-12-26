using System;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsHtmlExport
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for temporary files
            string imagePath = Path.Combine(Path.GetTempPath(), "SampleImage.png");
            string htmlOutputPath = Path.Combine(Directory.GetCurrentDirectory(), "ExportedWithBase64.html");

            try
            {
                // -------------------------------------------------
                // 1. Create a workbook with sample data
                // -------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Demo";

                // Populate some cells
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Widget");
                sheet.Cells["B2"].PutValue(19.99);
                sheet.Cells["A3"].PutValue("Gadget");
                sheet.Cells["B3"].PutValue(29.99);

                // -------------------------------------------------
                // 2. Create a simple PNG image in memory and save to disk
                // -------------------------------------------------
                // A 1x1 pixel transparent PNG (base64 encoded)
                const string pngBase64 =
                    "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+XK6cAAAAASUVORK5CYII=";
                byte[] pngBytes = Convert.FromBase64String(pngBase64);
                File.WriteAllBytes(imagePath, pngBytes);

                // -------------------------------------------------
                // 3. Insert the image into the worksheet
                // -------------------------------------------------
                // Add picture at cell C2 (row index 1, column index 2)
                if (File.Exists(imagePath))
                {
                    sheet.Pictures.Add(1, 2, imagePath);
                }
                else
                {
                    Console.Error.WriteLine($"Image file not found: {imagePath}");
                }

                // -------------------------------------------------
                // 4. Configure HTML save options to embed images as Base64
                // -------------------------------------------------
                HtmlSaveOptions htmlOptions = new HtmlSaveOptions
                {
                    ExportImagesAsBase64 = true,
                    ExportActiveWorksheetOnly = true,
                    ExportGridLines = true
                };

                // -------------------------------------------------
                // 5. Save the workbook as HTML with embedded Base64 images
                // -------------------------------------------------
                workbook.Save(htmlOutputPath, htmlOptions);

                Console.WriteLine("HTML export completed successfully.");
                Console.WriteLine($"Output file: {htmlOutputPath}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred during the export process:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Clean up temporary image file if it exists
                try
                {
                    if (File.Exists(imagePath))
                        File.Delete(imagePath);
                }
                catch
                {
                    // Suppress any cleanup errors
                }
            }
        }
    }
}