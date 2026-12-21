// Title: C# – Compute SHA256 checksum for a TIFF file generated with Aspose.Cells
// Common Searches: how to generate a SHA256 hash for a TIFF image saved using Aspose.Cells in C# | verify integrity of TIFF files created by Aspose.Cells workbook rendering | C# code example for computing file checksum after exporting worksheet to TIFF | Aspose.Cells ImageOrPrintOptions TIFF output checksum calculation
// Tags: compute SHA256 checksum C# | Aspose.Cells render worksheet to TIFF | verify TIFF file integrity Aspose.Cells | LZW compressed TIFF checksum | image export hash generation with Aspose.Cells

using System;
using System.IO;
using System.Security.Cryptography;
using Aspose.Cells;
using Aspose.Cells.Drawing;          // Required for ImageType enum
using Aspose.Cells.Rendering;

// The sample creates a workbook, fills it with data, configures page setup, and uses Aspose.Cells ImageOrPrintOptions to render the first worksheet to a LZW‑compressed 24‑bit TIFF file. After the file is saved, a helper method computes its SHA256 hash to confirm file integrity, printing the file path and checksum to the console while handling errors.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "ChecksumDemo";

            // Populate the worksheet with sample data
            worksheet.Cells["A1"].PutValue("TIFF Checksum Demonstration");
            for (int i = 1; i <= 100; i++)
            {
                worksheet.Cells[i, 0].PutValue($"Row {i}");
                worksheet.Cells[i, 1].PutValue(DateTime.Now.AddDays(i).ToString("yyyy-MM-dd"));
            }

            // Configure page setup to force multiple pages
            PageSetup pageSetup = worksheet.PageSetup;
            pageSetup.FitToPagesWide = 1;   // Fit width to one page
            pageSetup.FitToPagesTall = 0;   // Unlimited height (multiple pages)

            // Set image rendering options for TIFF output
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = ImageType.Tiff,                     // Use ImageType from Aspose.Cells.Drawing
                TiffCompression = TiffCompression.CompressionLZW,
                TiffColorDepth = ColorDepth.Format24bpp,
                HorizontalResolution = 300,
                VerticalResolution = 300
            };

            // Define output file path
            string tiffFilePath = "output.tiff";

            // Render the worksheet to a TIFF file
            SheetRender renderer = new SheetRender(worksheet, options);
            renderer.ToTiff(tiffFilePath);
            Console.WriteLine($"TIFF file saved to: {Path.GetFullPath(tiffFilePath)}");

            // Compute SHA256 checksum of the generated TIFF file if it exists
            if (File.Exists(tiffFilePath))
            {
                string checksum = ComputeSHA256Checksum(tiffFilePath);
                Console.WriteLine($"SHA256 checksum: {checksum}");
            }
            else
            {
                Console.Error.WriteLine("Error: TIFF file was not created.");
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }

    /// <param name="filePath">Full path to the file.</param>
    /// <returns>Hexadecimal string representation of the checksum.</returns>
    private static string ComputeSHA256Checksum(string filePath)
    {
        using (FileStream stream = File.OpenRead(filePath))
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] hash = sha256.ComputeHash(stream);
            return BitConverter.ToString(hash).Replace("-", "").ToLowerInvariant();
        }
    }
}
