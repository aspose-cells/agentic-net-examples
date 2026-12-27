using System;
using System.IO;
using Aspose.Cells;

namespace WorksheetBackgroundDemo
{
    class Program
    {
        /// <summary>
        /// Sets the background picture of the first worksheet in a workbook.
        /// Usage:
        ///   WorksheetBackgroundDemo.exe [workbookPath] [imagePath] [outputPath]
        /// If workbookPath does not exist, a new workbook will be created.
        /// If outputPath is omitted, the original workbookPath will be overwritten.
        /// </summary>
        static void Main(string[] args)
        {
            try
            {
                // Validate arguments
                if (args.Length < 2)
                {
                    Console.WriteLine("Insufficient arguments.");
                    Console.WriteLine("Usage: WorksheetBackgroundDemo.exe <workbookPath> <imagePath> [outputPath]");
                    return;
                }

                string workbookPath = args[0];
                string imagePath = args[1];
                string outputPath = args.Length >= 3 ? args[2] : workbookPath;

                // Verify image file exists
                if (!File.Exists(imagePath))
                {
                    Console.WriteLine($"Image file not found: {imagePath}");
                    return;
                }

                // Load or create workbook
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    Console.WriteLine($"Loading existing workbook: {workbookPath}");
                    workbook = new Workbook(workbookPath);
                }
                else
                {
                    Console.WriteLine("Workbook not found. Creating a new workbook.");
                    workbook = new Workbook();
                }

                // Access the first worksheet (or create one if none)
                Worksheet worksheet;
                if (workbook.Worksheets.Count > 0)
                {
                    worksheet = workbook.Worksheets[0];
                }
                else
                {
                    int newIndex = workbook.Worksheets.Add();
                    worksheet = workbook.Worksheets[newIndex];
                }

                // Add the picture to cover the whole sheet (acts as a background)
                // The picture is placed at the top-left cell (0,0) and spans a large range.
                // Adjust the range as needed for your specific sheet size.
                worksheet.Pictures.Add(0, 0, 0, 0, imagePath);
                Console.WriteLine($"Background picture added from: {imagePath}");

                // Ensure the output directory exists (if any)
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with background picture to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while setting the worksheet background picture:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}