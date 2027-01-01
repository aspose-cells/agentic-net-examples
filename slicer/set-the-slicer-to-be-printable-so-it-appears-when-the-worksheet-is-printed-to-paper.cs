using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Slicers;   // Required for Slicer class

namespace SlicerPrintDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output Excel files.
            // Adjust these paths as needed for your environment.
            string inputPath = "input.xlsx";
            string outputPath = "output_printable_slicer.xlsx";

            // Verify that the input file exists to avoid FileNotFoundException.
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Check if the worksheet contains any slicers.
                    if (sheet.Slicers.Count > 0)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {sheet.Slicers.Count} slicer(s).");

                        // Set each slicer to be printable.
                        foreach (Slicer slicer in sheet.Slicers)
                        {
                            // The IsPrintable property determines whether the slicer appears on printed pages.
                            slicer.IsPrintable = true;
                            Console.WriteLine($"- Slicer \"{slicer.Name}\" set to printable.");
                        }
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}