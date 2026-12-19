// Title: Convert an Excel worksheet that contains WordArt to high‑quality PNG images while preserving gradient fills using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells export worksheet with WordArt to PNG preserving gradient fill | How to render WordArt shapes from an Excel file as PNG images using Aspose.Cells | Aspose.Cells convert Excel sheet containing WordArt to PNG with correct colors | Sample code to enumerate WordArt objects and save them as PNG in C# | Render Excel worksheet to a single PNG page while keeping WordArt styling
// Tags: Aspose.Cells render WordArt PNG | SheetRender export worksheet to PNG C# | ImageOrPrintOptions OnePagePerSheet setting | enumerate WordArt shapes Aspose.Cells | gradient fill preservation Excel to PNG

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;

namespace WordArtToPngConverter
{
    // The example loads an XLSX workbook with Aspose.Cells, scans the first worksheet for shapes flagged as WordArt, logs each WordArt's name and cell position, configures ImageOrPrintOptions to render the entire sheet on one page, uses SheetRender to generate PNG files for each page, disposes resources, and reports success or any errors.
    class Program
    {
        static void Main(string[] args)
        {
            const string inputFile = "input.xlsx";
            const string outputFile = "output.png";

            try
            {
                // Verify that the input file exists
                if (!File.Exists(inputFile))
                {
                    Console.WriteLine($"Error: Input file \"{inputFile}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputFile);
                Worksheet sheet = workbook.Worksheets[0]; // Assuming the first worksheet contains the WordArt

                // Enumerate shapes and report WordArt objects
                Console.WriteLine("Scanning shapes for WordArt...");
                foreach (Shape shape in sheet.Shapes)
                {
                    if (shape.IsWordArt)
                    {
                        // Use UpperLeftRow/UpperLeftColumn to get the shape position
                        Console.WriteLine($"- Found WordArt: \"{shape.Name}\" at Row {shape.UpperLeftRow}, Column {shape.UpperLeftColumn}");
                    }
                }

                // Configure image rendering options (basic options that are widely supported)
                ImageOrPrintOptions renderOptions = new ImageOrPrintOptions
                {
                    OnePagePerSheet = true // Render the whole sheet on a single page
                };

                // Render the worksheet to PNG images
                SheetRender sheetRender = new SheetRender(sheet, renderOptions);
                try
                {
                    for (int pageIndex = 0; pageIndex < sheetRender.PageCount; pageIndex++)
                    {
                        string pageOutput = pageIndex == 0
                            ? outputFile
                            : Path.GetFileNameWithoutExtension(outputFile) + $"_page{pageIndex + 1}" + Path.GetExtension(outputFile);

                        Console.WriteLine($"Rendering page {pageIndex + 1}/{sheetRender.PageCount} to \"{pageOutput}\" ...");
                        sheetRender.ToImage(pageIndex, pageOutput);
                    }
                }
                finally
                {
                    // Dispose if the type implements IDisposable (available in newer versions)
                    if (sheetRender is IDisposable disposable)
                        disposable.Dispose();
                }

                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during conversion:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
