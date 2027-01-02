using System;
using System.IO;
using System.Threading.Tasks;
using Aspose.Cells;
using Aspose.Cells.Rendering;

namespace WorksheetToPngParallel
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate command‑line arguments.
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: WorksheetToPngParallel <input‑excel‑file> <output‑folder>");
                return;
            }

            string inputFile = args[0];
            string outputFolder = args[1];

            if (!File.Exists(inputFile))
            {
                Console.WriteLine($"Error: Input file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Ensure the output directory exists.
                Directory.CreateDirectory(outputFolder);

                // Load the workbook.
                Workbook workbook = new Workbook(inputFile);
                Console.WriteLine($"Workbook \"{Path.GetFileName(inputFile)}\" loaded. Contains {workbook.Worksheets.Count} worksheet(s).");

                // Parallel conversion of each worksheet.
                Parallel.ForEach(workbook.Worksheets, worksheet =>
                {
                    try
                    {
                        ConvertWorksheetToPng(worksheet, outputFolder);
                        Console.WriteLine($"[Thread {Task.CurrentId}] Worksheet \"{worksheet.Name}\" converted successfully.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"[Thread {Task.CurrentId}] Error converting worksheet \"{worksheet.Name}\": {ex.Message}");
                    }
                });

                Console.WriteLine("All worksheets have been processed.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Fatal error: {ex.Message}");
            }
        }

        /// <summary>
        /// Renders a single worksheet to one or more PNG files.
        /// Each page of the worksheet is saved as a separate PNG.
        /// </summary>
        /// <param name="worksheet">The worksheet to render.</param>
        /// <param name="outputFolder">Folder where PNG files will be written.</param>
        private static void ConvertWorksheetToPng(Worksheet worksheet, string outputFolder)
        {
            // Configure image options – PNG format, one page per sheet.
            ImageOrPrintOptions options = new ImageOrPrintOptions
            {
                ImageType = Aspose.Cells.Drawing.ImageType.Png,
                OnePagePerSheet = true,
                // Optional: increase resolution for higher quality.
                HorizontalResolution = 300,
                VerticalResolution = 300
            };

            // Create a SheetRender for the current worksheet.
            SheetRender sheetRender = new SheetRender(worksheet, options);

            // Render each page of the worksheet.
            for (int pageIndex = 0; pageIndex < sheetRender.PageCount; pageIndex++)
            {
                string safeSheetName = MakeFileSystemSafeName(worksheet.Name);
                string fileName = Path.Combine(
                    outputFolder,
                    $"{safeSheetName}_Page{pageIndex + 1}.png");

                // Render the page directly to a file.
                sheetRender.ToImage(pageIndex, fileName);
            }

            // Dispose the renderer to free native resources promptly.
            sheetRender.Dispose();
        }

        /// <summary>
        /// Replaces characters that are invalid in file names.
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