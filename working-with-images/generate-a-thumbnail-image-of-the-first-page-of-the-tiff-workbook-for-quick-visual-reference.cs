using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

class Program
{
    /// <summary>
    /// Generates a thumbnail image of the first page of a workbook rendered as PNG.
    /// </summary>
    /// <param name="args">
    /// args[0] - Path to the source Excel workbook (e.g., .xlsx, .xls).
    /// args[1] - Path where the thumbnail image (PNG) will be saved.
    /// </param>
    static void Main(string[] args)
    {
        if (args.Length != 2)
        {
            Console.WriteLine("Usage: Program.exe <sourceWorkbookPath> <thumbnailOutputPath>");
            return;
        }

        string workbookPath = args[0];
        string thumbnailPath = args[1];

        if (!File.Exists(workbookPath))
        {
            Console.WriteLine($"Error: Source workbook not found at '{workbookPath}'.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(workbookPath);
            Worksheet sheet = workbook.Worksheets[0]; // First worksheet

            // Configure rendering options for PNG output (lower resolution for thumbnail)
            ImageOrPrintOptions pngOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                HorizontalResolution = 150, // Adjust as needed for thumbnail size
                VerticalResolution = 150,
                OnePagePerSheet = true,
                PageIndex = 0,
                PageCount = 1
            };

            // Render the first page of the worksheet directly to a PNG stream
            using (MemoryStream pngStream = new MemoryStream())
            {
                SheetRender sheetRender = new SheetRender(sheet, pngOptions);
                sheetRender.ToImage(0, pngStream);
                pngStream.Position = 0; // Reset stream position

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(thumbnailPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the PNG stream to the specified thumbnail path
                File.WriteAllBytes(thumbnailPath, pngStream.ToArray());
            }

            Console.WriteLine($"Thumbnail generated successfully: {thumbnailPath}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while generating the thumbnail:");
            Console.WriteLine(ex.Message);
        }
    }
}