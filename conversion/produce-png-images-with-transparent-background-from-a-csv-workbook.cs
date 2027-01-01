// Title: Generate transparent PNG images from a CSV workbook using Aspose.Cells for .NET (C#)
// Common Searches: how to render a CSV worksheet to PNG with transparent background using Aspose.Cells C# | Aspose.Cells export CSV to multi‑page PNG with transparency in .NET | set transparent background for PNG output when converting CSV to image with Aspose.Cells | fit CSV data to a single page PNG using ImageOrPrintOptions in C# | C# code example for converting CSV to transparent PNG files with Aspose.Cells
// Tags: Aspose.Cells CSV to transparent PNG conversion | ImageOrPrintOptions transparent PNG rendering | SheetRender multi‑page PNG export | fit worksheet to single page Aspose.Cells | C# CSV workbook image export

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace CsvToTransparentPng
{
    // This example loads a CSV file into an Aspose.Cells Workbook, defines the used range as the print area, and configures ImageOrPrintOptions to produce PNG images with a transparent background at 300 DPI. Using SheetRender, each worksheet page is rendered to a separate PNG file while fitting the content to a single page, and resources are properly disposed after rendering.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the CSV file path
            string csvPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                csvPath = args[0];
            }
            else
            {
                // Default CSV file name in the executable directory
                csvPath = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "input.csv");
                if (!File.Exists(csvPath))
                {
                    Console.WriteLine("CSV file not found. Provide a valid path as a command‑line argument or place 'input.csv' beside the executable.");
                    return;
                }
            }

            try
            {
                // Load the CSV file into a workbook
                Workbook workbook = new Workbook(csvPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Adjust page setup so the whole sheet fits on one page
                PageSetup pageSetup = sheet.PageSetup;
                var maxRange = sheet.Cells.MaxDisplayRange; // Returns a Range object

                // Build print area address (e.g., "A1:D10")
                string startCell = CellsHelper.CellIndexToName(maxRange.FirstRow, maxRange.FirstColumn);
                string endCell = CellsHelper.CellIndexToName(
                    maxRange.FirstRow + maxRange.RowCount - 1,
                    maxRange.FirstColumn + maxRange.ColumnCount - 1);
                pageSetup.PrintArea = $"{startCell}:{endCell}";
                pageSetup.SetFitToPages(1, 1); // Fit to a single page

                // Configure image rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,   // PNG format (Aspose.Cells.Drawing.ImageType)
                    Transparent = true,          // Enable transparent background
                    HorizontalResolution = 300,  // Optional high DPI
                    VerticalResolution = 300
                };

                // Create a SheetRender for the worksheet (SheetRender does not implement IDisposable)
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                try
                {
                    int pageCount = renderer.PageCount;
                    Console.WriteLine($"Worksheet will be rendered to {pageCount} page(s).");

                    for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                    {
                        string outputFile = Path.Combine(
                            AppDomain.CurrentDomain.BaseDirectory,
                            $"output_page_{pageIndex + 1}.png");

                        // Render the page to a PNG file with transparent background
                        renderer.ToImage(pageIndex, outputFile);
                        Console.WriteLine($"Saved page {pageIndex + 1} to '{outputFile}'.");
                    }
                }
                finally
                {
                    // Release resources explicitly
                    renderer.Dispose();
                }

                Console.WriteLine("All pages have been rendered successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
