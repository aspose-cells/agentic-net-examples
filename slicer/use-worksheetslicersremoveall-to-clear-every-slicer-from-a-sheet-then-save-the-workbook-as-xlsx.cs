// Title: Remove all slicers from a worksheet using Aspose.Cells for .NET and save the workbook as XLSX
// Common Searches: Aspose.Cells C# code to delete every slicer on an Excel worksheet | How to clear slicer collection from a worksheet with Aspose.Cells .NET | Programmatically remove all slicers and export workbook as XLSX using Aspose.Cells | C# example for removing slicers from first worksheet in Aspose.Cells | Delete Excel slicers via Aspose.Cells and save the file in XLSX format
// Tags: worksheet slicer collection removal Aspose.Cells | Aspose.Cells slicer collection bulk removal | save workbook as xlsx using Aspose.Cells C# | SlicerCollection.RemoveAt loop example | clear Excel slicers Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers; // Required for SlicerCollection

namespace ClearSlicersExample
{
    // The example validates input arguments, loads the specified workbook, accesses the first worksheet, iterates through its SlicerCollection in reverse order to remove each slicer, ensures the output directory exists, and saves the modified workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Insufficient arguments.");
                Console.WriteLine("Usage: ClearSlicersExample.exe <inputWorkbookPath> <outputWorkbookPath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file does not exist: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Ensure there is at least one worksheet
                if (workbook.Worksheets.Count == 0)
                {
                    Console.WriteLine("Error: The workbook contains no worksheets.");
                    return;
                }

                // Access the first worksheet (modify as needed)
                Worksheet worksheet = workbook.Worksheets[0];

                // Remove all slicers from the worksheet
                SlicerCollection slicers = worksheet.Slicers;
                for (int i = slicers.Count - 1; i >= 0; i--)
                {
                    slicers.RemoveAt(i);
                }

                // Ensure the output directory exists
                string outputDir = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(outputDir) && !Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the modified workbook as XLSX
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"All slicers removed and workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
