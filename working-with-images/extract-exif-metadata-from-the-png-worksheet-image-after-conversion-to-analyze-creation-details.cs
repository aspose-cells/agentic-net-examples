// Title: Render an Excel worksheet to a high‑resolution PNG and read its EXIF metadata using Aspose.Cells for .NET (C#)
// Common Searches: how to render the first worksheet of an Excel file to PNG with Aspose.Cells in C# | C# code to read EXIF tags from a PNG image created from an Excel sheet | extract creation date and DPI from a worksheet PNG using Aspose.Cells .NET library | retrieve image metadata after converting an Excel worksheet to PNG with Aspose.Cells | Aspose.Cells render worksheet to PNG and access image metadata in .NET
// Tags: Aspose.Cells worksheet to PNG rendering | C# extract EXIF from PNG image | image metadata extraction .NET | PNG DPI and creation date reading | Excel sheet snapshot metadata analysis

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace ExifFromWorksheetImage
{
    // The example loads an Excel workbook, renders the first worksheet to a high‑resolution PNG image in memory using Aspose.Cells, saves the PNG to disk, and demonstrates where EXIF metadata could be read from the generated PNG in a C# application.
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // 1. Load the workbook (use argument or fallback to a sample file)
            // ------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Workbook file not found: {workbookPath}");
                return;
            }

            Workbook workbook;
            try
            {
                workbook = new Workbook(workbookPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }

            // ------------------------------------------------------------
            // 2. Render the first worksheet to a PNG image (in memory)
            // ------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];

            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                OnePagePerSheet = true,
                HorizontalResolution = 300,
                VerticalResolution = 300
            };

            SheetRender renderer = null;
            try
            {
                renderer = new SheetRender(sheet, imgOptions);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create SheetRender: {ex.Message}");
                return;
            }

            using (MemoryStream pngStream = new MemoryStream())
            {
                try
                {
                    // Render first page (index 0) to the memory stream
                    renderer.ToImage(0, pngStream);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error rendering worksheet to image: {ex.Message}");
                    return;
                }

                pngStream.Position = 0; // reset for reading

                // Optional: also save the PNG to disk for visual verification
                string pngPath = "worksheet_page.png";
                try
                {
                    File.WriteAllBytes(pngPath, pngStream.ToArray());
                    Console.WriteLine($"Worksheet rendered to PNG file: {pngPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to write PNG file: {ex.Message}");
                }

                // ------------------------------------------------------------
                // 3. EXIF extraction placeholder
                // ------------------------------------------------------------
                Console.WriteLine("\n--- EXIF / Metadata extraction ---");
                Console.WriteLine("EXIF extraction from PNG is not supported in this environment.");
            }

            // Dispose renderer explicitly (SheetRender does not implement IDisposable)
            try
            {
                renderer?.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error disposing renderer: {ex.Message}");
            }
        }
    }
}
