// Title: Convert an Excel worksheet to PNG while keeping gridlines visible with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells render worksheet to PNG with gridlines visible | How to keep Excel gridlines when exporting to PNG using Aspose.Cells | Save .xlsx sheet as PNG image preserving gridlines in .NET | Aspose.Cells ImageOrPrintOptions PNG OnePagePerSheet example | Command line tool to convert Excel sheet to PNG with gridlines C#
// Tags: worksheet to PNG conversion Aspose.Cells | preserve gridlines image rendering Aspose.Cells | ImageOrPrintOptions PNG Aspose.Cells | SheetRender export worksheet image C# | OnePagePerSheet rendering option

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;
using Aspose.Cells.Rendering;

namespace WorksheetToPngWithGridlines
{
    // This C# console application loads a workbook, forces the first worksheet’s gridlines to be visible, configures ImageOrPrintOptions for PNG with OnePagePerSheet enabled, and uses SheetRender to export each rendered page as a PNG file to a specified output folder, while handling missing files and folder creation errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Error: No input file specified.");
                Console.WriteLine("Usage: WorksheetToPngWithGridlines.exe <input.xlsx> [outputFolder]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            // Determine output folder
            string outputFolder;
            if (args.Length >= 2)
            {
                outputFolder = args[1];
                if (!Directory.Exists(outputFolder))
                {
                    try
                    {
                        Directory.CreateDirectory(outputFolder);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error: Unable to create output folder \"{outputFolder}\". {ex.Message}");
                        return;
                    }
                }
            }
            else
            {
                // Use the directory of the input file; fallback to current directory if null
                outputFolder = Path.GetDirectoryName(Path.GetFullPath(inputPath)) ?? Directory.GetCurrentDirectory();
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Select the first worksheet (adjust index or name as needed)
                Worksheet sheet = workbook.Worksheets[0];

                // Ensure gridlines are visible in the worksheet
                sheet.IsGridlinesVisible = true;

                // Configure image rendering options
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png,   // PNG output
                    OnePagePerSheet = true       // Render whole sheet on one page
                };

                // Create the renderer
                SheetRender renderer = new SheetRender(sheet, imgOptions);

                Console.WriteLine($"Rendering worksheet \"{sheet.Name}\" to PNG.");
                Console.WriteLine($"Total pages to render: {renderer.PageCount}");

                // Render each page (normally one page when OnePagePerSheet = true)
                for (int pageIndex = 0; pageIndex < renderer.PageCount; pageIndex++)
                {
                    string outputFile = Path.Combine(
                        outputFolder,
                        $"{Path.GetFileNameWithoutExtension(inputPath)}_Page{pageIndex + 1}.png");

                    try
                    {
                        renderer.ToImage(pageIndex, outputFile);
                        Console.WriteLine($"Saved page {pageIndex + 1} to \"{outputFile}\"");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Failed to save page {pageIndex + 1}: {ex.Message}");
                    }
                }

                Console.WriteLine("Conversion completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during conversion: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
