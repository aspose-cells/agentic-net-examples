using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RemoveOleObjectByLabel
{
    class Program
    {
        /// <summary>
        /// Removes an OLE object whose display label matches a specified string.
        /// Usage:
        ///   RemoveOleObjectByLabel.exe <inputFile> <outputFile> <labelToRemove>
        /// If arguments are omitted, defaults are used:
        ///   input.xlsx, output.xlsx, "UnwantedLabel"
        /// </summary>
        static int Main(string[] args)
        {
            // Resolve arguments with sensible defaults
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = args.Length > 1 ? args[1] : "output.xlsx";
            string targetLabel = args.Length > 2 ? args[2] : "UnwantedLabel";

            // Validate input file existence
            if (!File.Exists(inputPath))
            {
                Console.Error.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return 1;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                bool anyRemoved = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    OleObjectCollection oleObjects = sheet.OleObjects;
                    // Iterate backwards because we may remove items
                    for (int i = oleObjects.Count - 1; i >= 0; i--)
                    {
                        OleObject ole = oleObjects[i];
                        // The Label property holds the display text of the OLE object
                        if (string.Equals(ole.Label, targetLabel, StringComparison.OrdinalIgnoreCase))
                        {
                            Console.WriteLine($"Removing OLE object with label \"{ole.Label}\" from sheet \"{sheet.Name}\" (index {i}).");
                            oleObjects.RemoveAt(i);
                            anyRemoved = true;
                        }
                    }
                }

                if (!anyRemoved)
                {
                    Console.WriteLine($"No OLE object with label \"{targetLabel}\" was found in the workbook.");
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");

                return 0;
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An unexpected error occurred:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
                return 2;
            }
        }
    }
}