using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace AsposeCellsDataUriDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Create a sample workbook with some data.
                // ------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate a few cells so the rendered image is not empty.
                sheet.Cells["A1"].PutValue("Product");
                sheet.Cells["B1"].PutValue("Price");
                sheet.Cells["A2"].PutValue("Apple");
                sheet.Cells["B2"].PutValue(1.20);
                sheet.Cells["A3"].PutValue("Banana");
                sheet.Cells["B3"].PutValue(0.80);
                sheet.Cells["A4"].PutValue("Cherry");
                sheet.Cells["B4"].PutValue(2.50);

                // ------------------------------------------------------------
                // 2. Set up rendering options to produce a PNG image.
                // ------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,          // Output format (Aspose.Cells.Drawing.ImageType)
                    OnePagePerSheet = true,             // Render the whole sheet as one page
                    Transparent = true                  // Keep background transparent (optional)
                };

                // ------------------------------------------------------------
                // 3. Render the worksheet to a memory stream (no temporary file).
                // ------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                using (MemoryStream pngStream = new MemoryStream())
                {
                    // Render the first (and only) page to the stream.
                    renderer.ToImage(0, pngStream);

                    // Ensure the stream position is at the beginning for reading.
                    pngStream.Position = 0;

                    // ------------------------------------------------------------
                    // 4. Convert the PNG bytes to a Base64 string.
                    // ------------------------------------------------------------
                    byte[] pngBytes = pngStream.ToArray();
                    string base64 = Convert.ToBase64String(pngBytes);

                    // ------------------------------------------------------------
                    // 5. Build the data URI.
                    // ------------------------------------------------------------
                    string dataUri = $"data:image/png;base64,{base64}";

                    // ------------------------------------------------------------
                    // 6. Output the CSS snippet that embeds the data URI.
                    // ------------------------------------------------------------
                    string css = $".worksheet-background {{\n    background-image: url('{dataUri}');\n    background-repeat: no-repeat;\n    background-size: contain;\n}}";

                    Console.WriteLine("=== CSS with embedded worksheet image ===");
                    Console.WriteLine(css);
                }

                // ------------------------------------------------------------
                // Optional: Save the workbook to verify the source file (not required for the data URI).
                // ------------------------------------------------------------
                // workbook.Save("SampleWorkbook.xlsx");
            }
            catch (Exception ex)
            {
                // Any exception is printed to the console – we never hide failures.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}