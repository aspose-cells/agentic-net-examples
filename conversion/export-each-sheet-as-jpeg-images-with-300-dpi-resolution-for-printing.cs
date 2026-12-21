// Title: Export every worksheet in an Excel workbook to high‑resolution 300 DPI JPEG files using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells render each Excel sheet as separate 300 DPI JPEG for printing | How to convert Excel worksheets to high‑resolution JPEG images with Aspose.Cells .NET | Save Excel workbook pages as 300 DPI JPEG files using Aspose.Cells in a console application | Aspose.Cells SheetRender generate JPEG per worksheet with custom DPI in C# | Batch convert Excel sheets to 300 DPI JPEG images using Aspose.Cells API
// Tags: Aspose.Cells SheetRender JPEG conversion | 300 DPI image generation from Excel | C# high‑resolution Excel to JPEG conversion | ImageOrPrintOptions DPI setting Aspose.Cells | multiple worksheet JPEG rendering Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing; // For ImageType enum

namespace ExportSheetsToJpeg
{
    // The example loads an Excel workbook with Aspose.Cells, configures ImageOrPrintOptions for JPEG format at 300 DPI, and iterates through all worksheets. For each sheet a SheetRender is created, the page count is obtained, and every page is saved as a separate JPEG file named with the sheet and page numbers in a specified output folder. Errors are logged and native resources are disposed properly.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: ExportSheetsToJpeg <input_excel_file_path> [output_folder]");
                return;
            }

            string inputPath = args[0];
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                return;
            }

            // Determine output folder
            string outputFolder = args.Length > 1
                ? args[1]
                : Path.Combine(Path.GetDirectoryName(inputPath) ?? ".", "ExportedImages");

            try
            {
                Directory.CreateDirectory(outputFolder);
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error creating output directory \"{outputFolder}\": {ex.Message}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded. Sheets count: {workbook.Worksheets.Count}");

                // Prepare image options for 300 DPI JPEG
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Jpeg,
                    HorizontalResolution = 300,
                    VerticalResolution = 300
                    // OnePagePerSheet = false (default) – each page will be rendered separately
                };

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing sheet \"{sheet.Name}\" (index {sheet.Index})...");

                    SheetRender sheetRender = null;
                    try
                    {
                        // Create a SheetRender for the current worksheet
                        sheetRender = new SheetRender(sheet, imgOptions);
                        int pageCount = sheetRender.PageCount;
                        Console.WriteLine($"  Page count: {pageCount}");

                        // Render each page to a separate JPEG file
                        for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                        {
                            string outputFileName = $"{Path.GetFileNameWithoutExtension(inputPath)}_Sheet{sheet.Index + 1}_Page{pageIndex + 1}.jpg";
                            string outputPath = Path.Combine(outputFolder, outputFileName);

                            sheetRender.ToImage(pageIndex, outputPath);
                            Console.WriteLine($"    Saved page {pageIndex + 1} to \"{outputPath}\"");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Error processing sheet \"{sheet.Name}\": {ex.Message}");
                    }
                    finally
                    {
                        // Release native resources if any
                        sheetRender?.Dispose();
                    }
                }

                Console.WriteLine("Export completed successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred during processing: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
