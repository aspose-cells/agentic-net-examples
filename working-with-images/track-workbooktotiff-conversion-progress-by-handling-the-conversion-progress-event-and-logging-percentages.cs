// Title: How to track Excel workbook to TIFF conversion progress with IPageSavingCallback in Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells IPageSavingCallback example for monitoring workbook to TIFF conversion | log conversion percentage while exporting an Excel worksheet to multi‑page TIFF using Aspose.Cells | track page saving progress during SheetRender ToTiff operation in .NET | display progress of Excel to TIFF conversion with Aspose.Cells ImageOrPrintOptions | calculate and output percentage of pages saved when converting a workbook to TIFF in C#
// Tags: IPageSavingCallback implementation for TIFF export | SheetRender total page count retrieval | ImageOrPrintOptions TIFF LZW configuration | C# progress reporting during workbook conversion | Aspose.Cells conversion progress monitoring

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WorkbookToTiffProgressDemo
{
    // Custom callback to track page saving progress
    // The sample loads an Excel workbook, selects the first worksheet, and configures ImageOrPrintOptions for TIFF output with LZW compression. It uses SheetRender to obtain the total page count, attaches a custom ProgressCallback that implements IPageSavingCallback, and logs the current page number and completion percentage each time a page starts saving. Finally, it renders the worksheet to a TIFF file while reporting conversion progress.
    public class ProgressCallback : IPageSavingCallback
    {
        private readonly int _totalPages;

        public ProgressCallback(int totalPages)
        {
            _totalPages = totalPages;
        }

        // Called when a page starts saving
        public void PageStartSaving(PageStartSavingArgs args)
        {
            // Calculate percentage based on the page index (zero‑based)
            int currentPage = args.PageIndex + 1;
            double percent = (double)currentPage / _totalPages * 100;
            Console.WriteLine($"Saving page {currentPage}/{_totalPages} ({percent:0.##}% complete)");
        }

        // Called when a page finishes saving
        public void PageEndSaving(PageEndSavingArgs args)
        {
            // Optional: log completion of each page
            // Console.WriteLine($"Finished page {args.PageIndex + 1}");
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            // Paths – adjust as needed
            string inputFile = "input.xlsx";
            string outputFile = "output.tiff";

            // Verify input file exists
            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Input file \"{inputFile}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputFile);

                // Use the first worksheet for conversion
                Worksheet worksheet = workbook.Worksheets[0];

                // Configure image options for TIFF output
                ImageOrPrintOptions imageOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,
                    TiffCompression = TiffCompression.CompressionLZW
                    // Additional options (resolution, color depth, etc.) can be set here
                };

                // Create a renderer to obtain page count before rendering
                SheetRender sheetRender = new SheetRender(worksheet, imageOptions);
                int totalPages = sheetRender.PageCount;

                // Attach the progress callback
                imageOptions.PageSavingCallback = new ProgressCallback(totalPages);

                // Perform the conversion
                sheetRender.ToTiff(outputFile);

                Console.WriteLine("Workbook successfully converted to TIFF.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during conversion: {ex.Message}");
            }
        }
    }
}
