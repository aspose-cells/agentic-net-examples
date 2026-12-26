using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Rendering;
using Aspose.Cells.Drawing;   // Required for ImageType enum

namespace WorksheetToPngExporter
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Expects a single argument: the full path to the source Excel workbook.
        /// Each worksheet in the workbook will be rendered to one or more PNG files
        /// (one file per page) in the same directory as the source file.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length != 1)
            {
                Console.WriteLine("Usage: WorksheetToPngExporter <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Prepare image options for PNG output
                ImageOrPrintOptions imgOptions = new ImageOrPrintOptions
                {
                    ImageType = ImageType.Png   // Set output format to PNG
                };

                // Output directory (same as source file directory)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(workbookPath)) 
                                   ?? Directory.GetCurrentDirectory();

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    SheetRender sheetRender = null;
                    try
                    {
                        // Create a SheetRender for the current worksheet
                        sheetRender = new SheetRender(sheet, imgOptions);
                        int pageCount = sheetRender.PageCount;

                        // Render each page of the worksheet to a separate PNG file
                        for (int pageIndex = 0; pageIndex < pageCount; pageIndex++)
                        {
                            // Build a safe file name: WorksheetName_PageN.png
                            string safeSheetName = MakeFileSystemSafeName(sheet.Name);
                            string fileName = pageCount == 1
                                ? $"{safeSheetName}.png"
                                : $"{safeSheetName}_Page{pageIndex + 1}.png";

                            string fullPath = Path.Combine(outputDir, fileName);

                            // Render the page to the file
                            sheetRender.ToImage(pageIndex, fullPath);
                            Console.WriteLine($"Saved: {fullPath}");
                        }
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"Error processing worksheet '{sheet.Name}': {ex.Message}");
                    }
                    finally
                    {
                        // Release resources if SheetRender was created
                        sheetRender?.Dispose();
                    }
                }

                Console.WriteLine("All worksheets have been exported successfully.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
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