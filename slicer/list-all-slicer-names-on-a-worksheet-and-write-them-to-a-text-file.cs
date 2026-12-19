// Title: C# example to list all slicer names on an Excel worksheet and write them to a text file with Aspose.Cells
// Common Searches: how to extract slicer names from an Excel worksheet using Aspose.Cells in C# | c# code to enumerate slicers on a worksheet and save the names to a txt file | aspocells get slicer collection and write names to a text file | export Excel slicer names to a file with Aspose.Cells .NET API | list slicer objects on first worksheet and output their names in C#
// Tags: aspocells enumerate slicer collection | export slicer names to txt c# | retrieve worksheet slicer names .net | list excel slicers using aspocells | write slicer name list to file c#

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;

namespace ListSlicerNames
{
    // The sample loads an Excel workbook with Aspose.Cells, accesses the first worksheet, obtains its SlicerCollection, iterates through each Slicer to read the Name property (using a placeholder for unnamed slicers), and writes each name to a specified text file. It also handles cases where no slicers are present or the input file is missing.
    class Program
    {
        static void Main(string[] args)
        {
            // Expect two arguments: input Excel file path and output text file path
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: ListSlicerNames <input_excel_path> <output_text_path>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: The input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Use the first worksheet (you can modify this to select a specific sheet)
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the slicer collection for the worksheet
                SlicerCollection slicerCollection = worksheet.Slicers;

                // Prepare to write slicer names to the output file
                using (StreamWriter writer = new StreamWriter(outputPath, false))
                {
                    if (slicerCollection == null || slicerCollection.Count == 0)
                    {
                        writer.WriteLine("No slicers found on the worksheet.");
                        Console.WriteLine("No slicers found on the worksheet.");
                    }
                    else
                    {
                        foreach (Slicer slicer in slicerCollection)
                        {
                            // The Slicer class provides a Name property that holds the slicer name
                            string slicerName = slicer.Name ?? "(Unnamed Slicer)";
                            writer.WriteLine(slicerName);
                            Console.WriteLine($"Found slicer: {slicerName}");
                        }
                    }
                }

                Console.WriteLine($"Slicer names have been written to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
