using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // For ImageType enum
using Aspose.Cells.Rendering;

namespace AsposeCellsDataUriExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // 1. Create a new workbook and add some sample data
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                sheet.Cells["A1"].PutValue("Name");
                sheet.Cells["B1"].PutValue("Age");
                sheet.Cells["A2"].PutValue("John");
                sheet.Cells["B2"].PutValue(30);
                sheet.Cells["A3"].PutValue("Alice");
                sheet.Cells["B3"].PutValue(25);
                sheet.Cells["A4"].PutValue("Bob");
                sheet.Cells["B4"].PutValue(28);

                // 2. Configure rendering options for PNG output
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,   // Ensure PNG format
                    OnePagePerSheet = true       // Render the whole sheet as a single page
                };

                // 3. Render the first (and only) page of the worksheet to a memory stream
                SheetRender renderer = new SheetRender(sheet, renderOptions);
                using (MemoryStream pngStream = new MemoryStream())
                {
                    // Render page index 0 (first page) to the stream
                    renderer.ToImage(0, pngStream);

                    // Ensure the stream position is reset before reading
                    pngStream.Position = 0;

                    // 4. Convert the PNG bytes to a Base64 string
                    byte[] pngBytes = pngStream.ToArray();
                    string base64Png = Convert.ToBase64String(pngBytes);

                    // 5. Build the data URI for embedding in CSS
                    string dataUri = $"data:image/png;base64,{base64Png}";

                    // 6. Create a CSS snippet that uses the data URI as a background image
                    string cssSnippet = $".worksheet-background {{\n    background-image: url('{dataUri}');\n    background-repeat: no-repeat;\n    background-size: contain;\n}}";

                    // 7. Output the CSS to the console (or write to a file if desired)
                    Console.WriteLine("Generated CSS snippet:");
                    Console.WriteLine(cssSnippet);
                }
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
                Environment.Exit(1);
            }
        }
    }
}