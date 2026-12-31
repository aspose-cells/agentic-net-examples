using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExportWorksheetToPng
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Determine input workbook path (optional)
                string? inputPath = null;
                if (args.Length > 0 && File.Exists(args[0]))
                {
                    inputPath = args[0];
                }

                // Load existing workbook or create a sample one
                Workbook workbook;
                if (!string.IsNullOrEmpty(inputPath))
                {
                    Console.WriteLine($"Loading workbook from \"{inputPath}\"...");
                    workbook = new Workbook(inputPath);
                }
                else
                {
                    Console.WriteLine("No input file supplied. Creating a sample workbook in memory.");
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";

                    // Populate sample data
                    ws.Cells["A1"].PutValue("Product");
                    ws.Cells["B1"].PutValue("Quantity");
                    ws.Cells["C1"].PutValue("Price");
                    ws.Cells["A2"].PutValue("Apple");
                    ws.Cells["B2"].PutValue(10);
                    ws.Cells["C2"].PutValue(0.5);
                    ws.Cells["A3"].PutValue("Banana");
                    ws.Cells["B3"].PutValue(20);
                    ws.Cells["C3"].PutValue(0.3);
                    ws.Cells["A4"].PutValue("Total");
                    ws.Cells["C4"].Formula = "=SUM(C2:C3)";
                    workbook.CalculateFormula();
                }

                // Choose the first worksheet for export
                Worksheet worksheet = workbook.Worksheets[0];
                Console.WriteLine($"Exporting worksheet \"{worksheet.Name}\" to PNG...");

                // Configure image rendering options (150 DPI, PNG)
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Png,
                    HorizontalResolution = 150,
                    VerticalResolution = 150,
                    OnePagePerSheet = true
                };

                // Render the worksheet
                SheetRender renderer = new SheetRender(worksheet, options);
                try
                {
                    int pageCount = renderer.PageCount;
                    Console.WriteLine($"Total pages to render: {pageCount}");

                    for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                    {
                        string outputFileName = $"Worksheet_{worksheet.Name}_Page{pageIndex + 1}.png";
                        renderer.ToImage(pageIndex, outputFileName);
                        Console.WriteLine($"Saved page {pageIndex + 1} as \"{outputFileName}\"");
                    }
                }
                finally
                {
                    // Release resources if Dispose is available
                    renderer.Dispose();
                }

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}