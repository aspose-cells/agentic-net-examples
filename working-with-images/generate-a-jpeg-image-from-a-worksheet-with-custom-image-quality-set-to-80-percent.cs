// Title: Generate a JPEG image from an Excel worksheet with 80% quality using Aspose.Cells for .NET
// Common Searches: C# render Excel worksheet to JPEG with custom quality using Aspose.Cells | Aspose.Cells ImageOrPrintOptions set JPEG quality to 80 percent in .NET | Export first sheet of a workbook as a JPEG image with 150 DPI using SheetRender | Create JPEG from Excel file with specific compression level in C# Aspose.Cells | Render Excel worksheet page to high‑resolution JPEG in .NET
// Tags: worksheet to jpeg rendering Aspose.Cells | ImageOrPrintOptions JPEG quality setting | SheetRender export Excel sheet as image | custom JPEG compression Aspose.Cells .NET | set DPI for Excel to JPEG conversion

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetToJpeg
{
    // The example loads or creates an Excel workbook, configures ImageOrPrintOptions for JPEG format with 80% quality and 150 DPI, uses SheetRender to convert the first worksheet page to a JPEG file, and properly disposes all resources.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input workbook and output JPEG image
            string inputFile = "input.xlsx";
            string outputFile = "worksheet_image.jpg";

            Workbook workbook = null;
            SheetRender sheetRender = null;

            try
            {
                // Load an existing workbook if it exists; otherwise create a sample workbook
                if (File.Exists(inputFile))
                {
                    workbook = new Workbook(inputFile);
                }
                else
                {
                    workbook = new Workbook();
                    Worksheet ws = workbook.Worksheets[0];
                    ws.Name = "SampleSheet";

                    // Populate some sample data
                    ws.Cells["A1"].PutValue("Aspose.Cells");
                    ws.Cells["A2"].PutValue("Generate JPEG");
                    ws.Cells["B1"].PutValue(123);
                    ws.Cells["B2"].PutValue(DateTime.Now);
                    ws.Cells["C1"].PutValue("Quality 80%");

                    // Save the sample workbook for reference
                    workbook.Save(inputFile);
                }

                // Get the first worksheet (you can change the index as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure image rendering options
                ImageOrPrintOptions options = new ImageOrPrintOptions
                {
                    ImageType = Aspose.Cells.Drawing.ImageType.Jpeg, // JPEG format
                    Quality = 80,                                   // JPEG quality (0‑100)
                    HorizontalResolution = 150,                     // Optional DPI settings
                    VerticalResolution = 150
                };

                // Create a SheetRender object with the worksheet and options
                sheetRender = new SheetRender(worksheet, options);

                // Render the first page of the worksheet to a JPEG file
                // (If the worksheet spans multiple pages, you can loop over sheetRender.PageCount)
                sheetRender.ToImage(0, outputFile);

                Console.WriteLine($"Worksheet successfully rendered to JPEG with 80% quality: {outputFile}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while generating the JPEG image:");
                Console.Error.WriteLine(ex.Message);
            }
            finally
            {
                // Clean up resources
                sheetRender?.Dispose();
                workbook?.Dispose();
            }
        }
    }
}
