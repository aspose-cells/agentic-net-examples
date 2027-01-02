using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetToPngExporter
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Usage: WorksheetToPngExporter.exe <inputWorkbookPath> [outputDirectory]
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 1)
                {
                    Console.WriteLine("Error: Input workbook path is required.");
                    Console.WriteLine("Usage: WorksheetToPngExporter.exe <inputWorkbookPath> [outputDirectory]");
                    return;
                }

                string inputPath = args[0];
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Error: The file \"{inputPath}\" does not exist.");
                    return;
                }

                // Determine output directory
                string outputDir = args.Length >= 2 ? args[1] : Path.Combine(Path.GetDirectoryName(inputPath) ?? "", "PngOutputs");
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook loaded successfully. Worksheet count: {workbook.Worksheets.Count}");

                // Iterate through each worksheet
                for (int sheetIndex = 0; sheetIndex < workbook.Worksheets.Count; sheetIndex++)
                {
                    Worksheet sheet = workbook.Worksheets[sheetIndex];
                    string safeSheetName = MakeFileSystemSafeName(sheet.Name);

                    // Configure image options for PNG output
                    ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                    {
                        SaveFormat = SaveFormat.Png,
                        // Optional: set image quality or resolution if needed
                        // HorizontalResolution = 150,
                        // VerticalResolution = 150
                    };

                    // Create a SheetRender for the current worksheet
                    SheetRender sheetRender = new SheetRender(sheet, imgOptions);
                    int pageCount = sheetRender.PageCount;
                    Console.WriteLine($"Rendering worksheet \"{sheet.Name}\" ({pageCount} page(s)).");

                    // Render each page of the worksheet to a separate PNG file
                    for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                    {
                        string outputFileName = $"{safeSheetName}_page{pageIndex + 1}.png";
                        string outputPath = Path.Combine(outputDir, outputFileName);

                        // Render the page directly to a file
                        sheetRender.ToImage(pageIndex, outputPath);
                        Console.WriteLine($"Saved: {outputPath}");
                    }

                    // Dispose the renderer to free resources
                    sheetRender.Dispose();
                }

                Console.WriteLine("All worksheets have been exported successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Replaces characters that are invalid in file names with an underscore.
        /// </summary>
        private static string MakeFileSystemSafeName(string name)
        {
            foreach (char c in Path.GetInvalidFileNameChars())
            {
                name = name.Replace(c, '_');
            }
            return name;
        }
    }
}