// Title: Save a multi‑page TIFF generated from an Excel worksheet to a UNC network share using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export worksheet to multi-page TIFF on network share | How to write TIFF file to UNC path with SheetRender in .NET | C# create directory and save Aspose.Cells TIFF to \\server\share | Render Excel sheet to LZW compressed TIFF and store on network folder using Aspose.Cells | Save Aspose.Cells generated TIFF directly to network share without intermediate file
// Tags: SheetRender ToTiff UNC path | multi-page TIFF export Aspose.Cells | LZW compressed TIFF generation .NET | ensure network directory exists C# | Aspose.Cells image export to network share

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace AsposeCellsTiffNetworkSave
{
    // The example determines a UNC network path (or uses a default), creates the target directory if needed, builds a sample workbook with styled cells, configures ImageOrPrintOptions for a 24‑bit LZW‑compressed TIFF at 300 DPI, and uses SheetRender.ToTiff to write a multi‑page TIFF directly to the network share, handling any errors that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Determine the network share path where the TIFF will be saved.
            //    You can pass the UNC path as the first command‑line argument.
            //    If none is supplied, a default path is used (modify as needed).
            // -----------------------------------------------------------------
            string networkTiffPath = args.Length > 0
                ? args[0]
                : @"\\myserver\shared\GeneratedWorkbook.tiff";

            Console.WriteLine($"Target TIFF path: {networkTiffPath}");

            try
            {
                // -----------------------------------------------------------------
                // 2. Ensure the directory part of the UNC path exists.
                //    Directory.CreateDirectory works with UNC paths as well.
                // -----------------------------------------------------------------
                string directory = Path.GetDirectoryName(networkTiffPath);
                if (string.IsNullOrEmpty(directory))
                {
                    throw new ArgumentException("The provided path does not contain a directory component.");
                }

                if (!Directory.Exists(directory))
                {
                    Console.WriteLine($"Directory does not exist. Creating: {directory}");
                    Directory.CreateDirectory(directory);
                }

                // -----------------------------------------------------------------
                // 3. Create a sample workbook (or load an existing one).
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                // Populate some cells with data and formatting to demonstrate TIFF options.
                sheet.Cells["A1"].PutValue("Aspose.Cells TIFF Export Demo");
                sheet.Cells["A2"].PutValue(DateTime.Now);
                sheet.Cells["B1"].PutValue("Colored Cell");
                Style coloredStyle = sheet.Cells["B1"].GetStyle();
                coloredStyle.Font.Color = System.Drawing.Color.White;
                coloredStyle.ForegroundColor = System.Drawing.Color.DarkBlue;
                coloredStyle.Pattern = BackgroundType.Solid;
                sheet.Cells["B1"].SetStyle(coloredStyle);

                // -----------------------------------------------------------------
                // 4. Configure ImageOrPrintOptions for TIFF output.
                // -----------------------------------------------------------------
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Tiff,                     // Export as TIFF
                    TiffCompression = TiffCompression.CompressionLZW, // LZW compression
                    TiffColorDepth = ColorDepth.Format24bpp,        // 24‑bit color depth
                    HorizontalResolution = 300,                    // 300 DPI
                    VerticalResolution = 300,
                    OnePagePerSheet = false                         // All pages in one multi‑page TIFF
                };

                // -----------------------------------------------------------------
                // 5. Render the worksheet to a multi‑page TIFF file directly to the UNC path.
                //    SheetRender.ToTiff writes the file in one call.
                // -----------------------------------------------------------------
                SheetRender renderer = new SheetRender(sheet, imgOptions);
                renderer.ToTiff(networkTiffPath);

                Console.WriteLine("TIFF file successfully saved to the network share.");
            }
            catch (Exception ex)
            {
                // -----------------------------------------------------------------
                // 6. Report any errors – do not hide failures.
                // -----------------------------------------------------------------
                Console.Error.WriteLine("An error occurred while generating or saving the TIFF file:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}
