using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace AsposeCellsBrightnessAdjust
{
    class Program
    {
        static void Main(string[] args)
        {
            const string inputWorkbookPath = "input.xlsx";
            const string outputImagePath = "worksheet_bright.png";

            try
            {
                // Ensure the input workbook exists; create a simple one if missing
                if (!File.Exists(inputWorkbookPath))
                {
                    var wb = new Workbook();
                    var ws = wb.Worksheets[0];
                    ws.Cells["A1"].PutValue("Sample Data");
                    ws.Cells["B1"].PutValue(123);
                    wb.Save(inputWorkbookPath);
                    wb.Dispose();
                    Console.WriteLine($"Created sample workbook '{inputWorkbookPath}'.");
                }

                // Load the workbook
                var workbook = new Workbook(inputWorkbookPath);
                var worksheet = workbook.Worksheets[0];

                // Set rendering options for PNG output
                var renderOptions = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    OnePagePerSheet = true
                };

                // Render the first page of the worksheet directly to a PNG file
                var sheetRender = new SheetRender(worksheet, renderOptions);
                sheetRender.ToImage(0, outputImagePath);

                Console.WriteLine($"Worksheet rendered and saved to '{outputImagePath}'.");
                workbook.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}