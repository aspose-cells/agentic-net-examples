// Title: Convert an Excel workbook loaded from a MemoryStream to high‑resolution 300 DPI PNG images with Aspose.Cells for .NET
// Common Searches: how to export Excel worksheets to 300 DPI PNG using Aspose.Cells in C# | load Excel file from byte array and save each sheet as PNG with Aspose.Cells | Aspose.Cells render workbook from MemoryStream to high resolution PNG images | C# generate PNG images from Excel sheets with specific DPI using Aspose.Cells | save Excel workbook pages as separate PNG files with 300 DPI in .NET
// Tags: Aspose.Cells MemoryStream workbook loading | ImageOrPrintOptions 300 DPI PNG export | SheetRender export worksheet to PNG | C# high‑resolution Excel to PNG conversion | Aspose.Cells per‑sheet PNG rendering

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing; // Added for ImageType enum
using Aspose.Cells.Rendering;

// The example reads an Excel file into a byte array, creates a Workbook from a MemoryStream, configures ImageOrPrintOptions for PNG output at 300 DPI, iterates through each worksheet with SheetRender, and saves every rendered page as a separate PNG file in the chosen output folder.
class Program
{
    /// <param name="args">
    /// args[0] - Path to the source Excel file (required).
    /// args[1] - Output directory where PNG files will be written (optional, defaults to the current directory).
    /// </param>
    static void Main(string[] args)
    {
        try
        {
            // -----------------------------------------------------------------
            // Validate input arguments
            // -----------------------------------------------------------------
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: Program <input_excel_path> [output_directory]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            string outputDir = args.Length > 1 ? args[1] : Directory.GetCurrentDirectory();
            if (!Directory.Exists(outputDir))
            {
                Console.WriteLine($"Output directory \"{outputDir}\" does not exist. Creating it.");
                Directory.CreateDirectory(outputDir);
            }

            // -----------------------------------------------------------------
            // Load the workbook into a memory stream
            // -----------------------------------------------------------------
            byte[] fileBytes = File.ReadAllBytes(inputPath);
            using (MemoryStream ms = new MemoryStream(fileBytes))
            {
                // The Workbook constructor that accepts a Stream reads the entire stream.
                Workbook workbook = new Workbook(ms);

                // -----------------------------------------------------------------
                // Configure rendering options for PNG with 300 DPI
                // -----------------------------------------------------------------
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,          // Use the correct enum from Aspose.Cells.Drawing
                    HorizontalResolution = 300, // DPI horizontally
                    VerticalResolution = 300,   // DPI vertically
                    OnePagePerSheet = true      // Render each sheet as a single page (optional)
                };

                // -----------------------------------------------------------------
                // Iterate through all worksheets and render each page
                // -----------------------------------------------------------------
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIndex];
                    SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                    int pageCount = sheetRender.PageCount;

                    for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                    {
                        string outputFileName = $"Sheet{sheetIndex + 1}_Page{pageIndex + 1}.png";
                        string outputPath = Path.Combine(outputDir, outputFileName);

                        // Render the page directly to a file
                        sheetRender.ToImage(pageIndex, outputPath);
                        Console.WriteLine($"Saved: {outputPath}");
                    }

                    // Dispose the renderer to free native resources
                    sheetRender.Dispose();
                }

                // Dispose the workbook (optional, as it implements IDisposable)
                workbook.Dispose();
            }

            Console.WriteLine("Rendering completed successfully.");
        }
        catch (Exception ex)
        {
            // Report any unexpected errors without swallowing them
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
