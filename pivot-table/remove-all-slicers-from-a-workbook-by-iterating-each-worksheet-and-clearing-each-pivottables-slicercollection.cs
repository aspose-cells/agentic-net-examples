// Title: How to remove every slicer from an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: C# code to delete all slicers from an Excel file with Aspose.Cells | Aspose.Cells remove slicer collection from each worksheet programmatically | Clear slicers in a workbook using Aspose.Cells .NET API | Iterate worksheets and remove slicers in Aspose.Cells C# example | Delete slicer objects from Excel workbook via Aspose.Cells library
// Tags: Aspose.Cells remove slicers C# | clear slicer collection worksheet Aspose.Cells | remove all slicers Excel .NET | iterate worksheets Aspose.Cells slicer removal | Excel workbook slicer cleanup Aspose

using System;
using Aspose.Cells;
using Aspose.Cells.Slicers;

namespace RemoveAllSlicers
{
    // A C# console application that takes input and output file paths, loads the Excel workbook with Aspose.Cells, iterates through each worksheet, checks for a non‑empty SlicerCollection, and calls Clear() to delete all slicer objects before saving the modified workbook. Includes basic argument validation and exception handling.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate command‑line arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Incorrect number of arguments.");
                Console.WriteLine("Usage: RemoveAllSlicers.exe <inputFilePath> <outputFilePath>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            // Verify that the input file exists
            if (!System.IO.File.Exists(inputPath))
            {
                Console.WriteLine($"Input file not found: {inputPath}");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // The SlicerCollection is accessed via the Worksheet.Slicers property.
                    // Clear removes all slicer objects from the worksheet.
                    SlicerCollection slicers = sheet.Slicers;
                    if (slicers != null && slicers.Count > 0)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" has {slicers.Count} slicer(s). Removing them...");
                        slicers.Clear();
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"All slicers removed. Workbook saved to: {outputPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
