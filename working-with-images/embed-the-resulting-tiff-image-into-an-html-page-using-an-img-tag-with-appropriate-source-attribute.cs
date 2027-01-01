// Title: Convert an Excel workbook to a single LZW‑compressed TIFF image and embed it in an HTML page using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells convert Excel workbook to LZW compressed TIFF | How to render an entire workbook as one TIFF image with Aspose.Cells | Generate an HTML page that displays a TIFF file created from Excel in .NET | Aspose.Cells ImageOrPrintOptions settings for TIFF output in C# | Create a web preview of an Excel file by embedding a TIFF image in an img tag
// Tags: Aspose.Cells workbook to TIFF conversion | ImageOrPrintOptions LZW compression C# | WorkbookRender ToImage single TIFF output | C# generate HTML page with embedded image | Excel preview as TIFF for web using Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering; // for ImageOrPrintOptions, WorkbookRender, ColorDepth, TiffCompression

// The example loads an Excel workbook, configures ImageOrPrintOptions for a 24‑bit LZW‑compressed TIFF at 300 dpi, renders the whole workbook to a single TIFF file with WorkbookRender, and then creates a minimal HTML file that embeds the generated TIFF via an <img> tag.
class Program
{
    static void Main()
    {
        // Define file paths (adjust as needed)
        string inputExcelPath = "input.xlsx";
        string outputTiffPath = "output.tiff";
        string outputHtmlPath = "output.html";

        try
        {
            // Verify that the input Excel file exists
            if (!File.Exists(inputExcelPath))
            {
                Console.WriteLine($"Error: Input file \"{inputExcelPath}\" not found.");
                return;
            }

            // Load the workbook
            Workbook workbook = new Workbook(inputExcelPath);

            // Configure image rendering options for TIFF output
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Tiff,
                TiffCompression = TiffCompression.CompressionLZW,
                TiffColorDepth = ColorDepth.Format24bpp,
                HorizontalResolution = 300,
                VerticalResolution = 300
            };

            // Render the entire workbook to a single TIFF image
            WorkbookRender renderer = null;
            try
            {
                renderer = new WorkbookRender(workbook, imgOptions);
                renderer.ToImage(outputTiffPath);
                Console.WriteLine($"TIFF image generated at: {Path.GetFullPath(outputTiffPath)}");
            }
            finally
            {
                // Ensure resources are released
                renderer?.Dispose();
            }

            // Build a simple HTML page that embeds the generated TIFF image
            string htmlContent = $@"
<!DOCTYPE html>
<html>
<head>
    <meta charset=""UTF-8"">
    <title>Workbook TIFF Preview</title>
</head>
<body>
    <h1>Workbook Rendered as TIFF</h1>
    <img src=""{Path.GetFileName(outputTiffPath)}"" alt=""Workbook TIFF"" />
</body>
</html>";

            // Write the HTML file to disk
            File.WriteAllText(outputHtmlPath, htmlContent);
            Console.WriteLine($"HTML page generated at: {Path.GetFullPath(outputHtmlPath)}");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred during processing:");
            Console.WriteLine(ex.Message);
            Console.WriteLine(ex.StackTrace);
        }
    }
}
