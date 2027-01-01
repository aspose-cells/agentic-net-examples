using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeCountChecker
{
    class Program
    {
        static void Main(string[] args)
        {
            // Determine the workbook file path.
            string workbookPath;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                workbookPath = args[0];
            }
            else
            {
                Console.WriteLine("Please provide a valid Excel file path as the first argument.");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                bool anyFound = false;

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the ShapeCollection for the current worksheet.
                    ShapeCollection shapes = sheet.Shapes;

                    // Count the shapes.
                    int shapeCount = shapes.Count;

                    // If the count exceeds ten, output the worksheet name and count.
                    if (shapeCount > 10)
                    {
                        anyFound = true;
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains {shapeCount} shapes ( > 10 ).");
                    }
                }

                if (!anyFound)
                {
                    Console.WriteLine("No worksheets contain more than ten shapes.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }
    }
}