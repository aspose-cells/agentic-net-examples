// Title: Export a single worksheet to a high‑resolution PNG with transparent background using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# export specific worksheet to PNG with 300 DPI | How to render an Excel sheet as a transparent PNG using Aspose.Cells .NET | Set image resolution and enable transparency when converting Excel to image in C# | C# code example to save a worksheet as a high‑resolution PNG with transparent background | Aspose.Cells SheetRender transparent background PNG example
// Tags: worksheet to PNG conversion Aspose.Cells | ImageOrPrintOptions 300 DPI | transparent PNG rendering Aspose.Cells | SheetRender single worksheet export | high resolution Excel image export .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

// The sample loads an Excel workbook, selects a worksheet by name (or defaults to the first sheet), configures ImageOrPrintOptions for PNG format with 300 DPI horizontal and vertical resolution and enables transparency, then uses SheetRender to export the first page of that worksheet as a PNG image.
class Program
{
    static void Main(string[] args)
    {
        // Input Excel file path (ensure this file exists in the working directory)
        string inputFile = "input.xlsx";

        // Name of the worksheet to export (change as needed)
        string worksheetName = "Sheet1";

        // Output image file path (PNG supports transparency)
        string outputImage = "Sheet1.png";

        // Verify that the input file exists
        if (!File.Exists(inputFile))
        {
            Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
            return;
        }

        try
        {
            // Load the workbook
            Workbook workbook = new Workbook(inputFile);

            // Retrieve the worksheet by name; fallback to the first sheet if not found
            Worksheet worksheet;
            try
            {
                worksheet = workbook.Worksheets[worksheetName];
            }
            catch (ArgumentException)
            {
                Console.WriteLine($"Warning: Worksheet \"{worksheetName}\" not found. Using the first worksheet instead.");
                worksheet = workbook.Worksheets[0];
            }

            // Configure image rendering options
            ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
            {
                ImageType = ImageType.Png,          // PNG supports transparent background
                HorizontalResolution = 300,         // 300 DPI horizontally
                VerticalResolution = 300,           // 300 DPI vertically
                Transparent = true                  // Enable transparent background
            };

            // Render the specified worksheet to an image
            SheetRender renderer = new SheetRender(worksheet, imgOptions);
            renderer.ToImage(0, outputImage);

            Console.WriteLine($"Worksheet \"{worksheet.Name}\" successfully exported to \"{outputImage}\" with 300 DPI and transparent background.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
