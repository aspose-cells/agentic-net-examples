using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeCollectionMonitor
{
    class Program
    {
        // Threshold for heavy graphics (number of shapes in a worksheet)
        private const int ShapeCountThreshold = 100;

        static void Main(string[] args)
        {
            // Determine the input workbook path
            string workbookPath;
            if (args.Length > 0 && !string.IsNullOrWhiteSpace(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                workbookPath = "input.xlsx";
                Console.WriteLine($"No workbook path supplied. Using default: {workbookPath}");
            }

            // Verify that the file exists
            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The workbook file \"{workbookPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);
                Console.WriteLine($"Workbook \"{Path.GetFileName(workbookPath)}\" loaded successfully.");

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the ShapeCollection for the current worksheet
                    ShapeCollection shapes = sheet.Shapes;

                    // Get the count of shapes
                    int shapeCount = shapes.Count;

                    // Log information
                    Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {shapeCount} shape(s).");

                    // Check against the threshold
                    if (shapeCount > ShapeCountThreshold)
                    {
                        Console.WriteLine($"WARNING: Worksheet \"{sheet.Name}\" exceeds the heavy graphics threshold of {ShapeCountThreshold} shapes (actual: {shapeCount}).");
                    }
                }

                Console.WriteLine("Shape analysis completed.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }
    }
}