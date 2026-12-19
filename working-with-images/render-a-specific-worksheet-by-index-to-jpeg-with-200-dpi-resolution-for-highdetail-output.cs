// Title: Render a worksheet by zero‑based index to a high‑resolution JPEG (200 DPI) using Aspose.Cells for .NET
// Common Searches: c# aspnet render excel worksheet to jpeg with 200 dpi using Aspose.Cells | how to export a specific sheet from an xlsx file to high‑resolution jpeg in C# | Aspose.Cells SheetRender render single worksheet to JPEG at 200 DPI | command line tool to convert Excel sheet index to jpeg image with custom resolution | C# code sample for saving Excel worksheet as 200 DPI JPEG using ImageOrPrintOptions
// Tags: worksheet index to JPEG rendering Aspose.Cells | ImageOrPrintOptions 200 DPI JPEG export | SheetRender single sheet high‑resolution image | C# Aspose.Cells export Excel to JPEG | OnePagePerSheet JPEG output

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace WorksheetToJpegRenderer
{
    // The example loads an Excel workbook, validates a zero‑based worksheet index supplied via command line, and uses Aspose.Cells to render the selected worksheet to JPEG files. ImageOrPrintOptions are set to JPEG format with 200 DPI horizontal and vertical resolution and OnePagePerSheet enabled, producing a single high‑detail image per sheet. The SheetRender object performs the rendering, saves each page as a JPEG file, and is disposed after completion.
    class Program
    {
        /// <param name="args">
        /// args[0] – Path to the source Excel workbook (e.g., "input.xlsx").
        /// args[1] – Zero‑based worksheet index to render (e.g., "0").
        /// args[2] – (Optional) Base name for output files (default: "output").
        /// </param>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Usage: WorksheetToJpegRenderer <inputWorkbookPath> <worksheetIndex> [outputBaseName]");
                    Console.WriteLine("Example: WorksheetToJpegRenderer sample.xlsx 0 sheetImage");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                    return;
                }

                if (!int.TryParse(args[1], out int sheetIndex) || sheetIndex < 0)
                {
                    Console.WriteLine("Error: Worksheet index must be a non‑negative integer.");
                    return;
                }

                string outputBaseName = args.Length >= 3 ? args[2] : "output";

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Verify the requested worksheet exists
                if (sheetIndex >= workbook.Worksheets.Count)
                {
                    Console.WriteLine($"Error: Worksheet index {sheetIndex} is out of range. The workbook contains {workbook.Worksheets.Count} worksheets (0‑based).");
                    return;
                }

                Worksheet worksheet = workbook.Worksheets[sheetIndex];
                Console.WriteLine($"Rendering worksheet \"{worksheet.Name}\" (index {sheetIndex})...");

                // Configure image rendering options
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,          // Output format
                    HorizontalResolution = 200,          // 200 DPI horizontally
                    VerticalResolution = 200,            // 200 DPI vertically
                    OnePagePerSheet = true               // Render the whole sheet onto a single page
                };

                // Create the SheetRender object
                SheetRender sheetRender = new SheetRender(worksheet, renderOptions);

                // Render each page (normally only one page because OnePagePerSheet = true)
                for (int page = 0; page < sheetRender.PageCount; page++)
                {
                    string outputFile = $"{outputBaseName}_page{page + 1}.jpg";
                    sheetRender.ToImage(page, outputFile);
                    Console.WriteLine($"Saved page {page + 1} to \"{outputFile}\"");
                }

                // Clean up
                sheetRender.Dispose();
                Console.WriteLine("Rendering completed successfully.");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
