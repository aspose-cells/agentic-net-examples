// Title: Convert multiple XLSX workbooks to high‑resolution PNG images (150 DPI) in C# using Aspose.Cells
// Common Searches: C# batch convert Excel .xlsx files to PNG with 150 DPI using Aspose.Cells | How to render each worksheet of an XLSX workbook as a single PNG image in .NET | Aspose.Cells ImageOrPrintOptions set resolution 150 DPI for PNG export | Save all worksheets from multiple Excel files to PNG in a specific output folder with C# | Process a directory of .xlsx files and export each sheet to PNG using Aspose.Cells
// Tags: Aspose.Cells batch XLSX to PNG conversion | ImageOrPrintOptions set 150 DPI PNG | SheetRender render worksheet to single PNG | C# sanitize worksheet name for file path | export Excel workbook pages as PNG files

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace BatchXlsxToPng
{
    // The C# program scans an input folder for .xlsx files, loads each workbook with Aspose.Cells, and iterates through all worksheets. It configures ImageOrPrintOptions to produce PNG images at 150 DPI and forces one page per sheet. Using SheetRender, each worksheet (or page) is saved as a PNG file with a file‑system‑safe name into a designated output folder, handling errors per file.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output directories
            string inputFolder;
            string outputFolder;

            if (args.Length >= 2)
            {
                inputFolder = args[0];
                outputFolder = args[1];
            }
            else
            {
                Console.WriteLine("Usage: BatchXlsxToPng <inputFolder> <outputFolder>");
                Console.WriteLine("No arguments supplied, using default folders relative to executable.");
                inputFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "InputXlsx");
                outputFolder = Path.Combine(AppDomain.CurrentDomain.BaseDirectory, "OutputPng");
            }

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Input folder does not exist: {inputFolder}");
                return;
            }

            // Ensure output folder exists
            Directory.CreateDirectory(outputFolder);

            // Get all .xlsx files (including .xls if needed)
            string[] xlsxFiles = Directory.GetFiles(inputFolder, "*.xlsx", SearchOption.TopDirectoryOnly);

            if (xlsxFiles.Length == 0)
            {
                Console.WriteLine($"No XLSX files found in {inputFolder}");
                return;
            }

            foreach (string filePath in xlsxFiles)
            {
                try
                {
                    Console.WriteLine($"Processing file: {Path.GetFileName(filePath)}");

                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Iterate through each worksheet
                    for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                    {
                        Worksheet sheet = workbook.Worksheets[sheetIndex];

                        // Configure image options
                        ImageOrPrintOptions options = new ImageOrPrintOptions
                        {
                            ImageType = Aspose.Cells.Drawing.ImageType.Png,
                            HorizontalResolution = 150,
                            VerticalResolution = 150,
                            OnePagePerSheet = true // Render the whole sheet on a single page
                        };

                        // Create SheetRender for the current worksheet
                        SheetRender sheetRender = new SheetRender(sheet, options);

                        // Render each page (normally one page because of OnePagePerSheet)
                        for (int pageIndex = 0; pageIndex < sheetRender.PageCount; pageIndex++)
                        {
                            string safeSheetName = MakeFileSystemSafe(sheet.Name);
                            string outputFileName = $"{Path.GetFileNameWithoutExtension(filePath)}_{safeSheetName}_page{pageIndex + 1}.png";
                            string outputPath = Path.Combine(outputFolder, outputFileName);

                            // Save the rendered page to PNG file
                            sheetRender.ToImage(pageIndex, outputPath);
                            Console.WriteLine($"  Saved: {outputFileName}");
                        }

                        // Dispose the render object
                        sheetRender.Dispose();
                    }

                    // Dispose workbook (optional, as it implements IDisposable)
                    workbook.Dispose();
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing file '{Path.GetFileName(filePath)}': {ex.Message}");
                }
            }

            Console.WriteLine("Batch conversion completed.");
        }

        private static string MakeFileSystemSafe(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}
