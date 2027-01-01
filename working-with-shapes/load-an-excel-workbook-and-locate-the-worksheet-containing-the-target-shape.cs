// Title: Locate a specific named shape in an Excel workbook using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# find shape by name across all worksheets | how to get worksheet name of a drawing object in an Excel file with Aspose.Cells | search for a specific shape in a loaded workbook using Aspose.Cells API | C# code to locate a named shape in Excel using Aspose.Cells library | iterate worksheets to locate a shape with a given Name property in Aspose.Cells
// Tags: find shape by name Aspose.Cells C# | iterate worksheets shapes collection Aspose.Cells | retrieve worksheet index for named shape Aspose.Cells | load workbook and search drawing objects Aspose.Cells | shape Name property comparison Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsShapeLocator
{
    // The example loads an Excel workbook with Aspose.Cells, iterates through each worksheet's Shapes collection, compares each shape's Name property to a target name (default "MyShape"), and outputs the worksheet name and index where the shape is found, including file‑existence validation and exception handling.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the Excel file (required).
        /// args[1] - Name of the target shape to locate (optional, defaults to "MyShape").
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: AsposeCellsShapeLocator <excel-file-path> [shape-name]");
                return;
            }

            string excelPath = args[0];
            string targetShapeName = args.Length > 1 ? args[1] : "MyShape";

            // Ensure the file exists before attempting to load
            if (!System.IO.File.Exists(excelPath))
            {
                Console.WriteLine($"Error: The file \"{excelPath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook using the file path constructor
                using (Workbook workbook = new Workbook(excelPath))
                {
                    bool shapeFound = false;

                    // Iterate through all worksheets in the workbook
                    foreach (Worksheet worksheet in workbook.Worksheets)
                    {
                        // Each worksheet has a Shapes collection
                        foreach (Shape shape in worksheet.Shapes)
                        {
                            // Compare the shape's Name property with the target name
                            if (string.Equals(shape.Name, targetShapeName, StringComparison.OrdinalIgnoreCase))
                            {
                                Console.WriteLine($"Shape \"{targetShapeName}\" found in worksheet \"{worksheet.Name}\" (Index: {worksheet.Index}).");
                                shapeFound = true;
                                break; // Exit inner loop
                            }
                        }

                        if (shapeFound)
                        {
                            break; // Exit outer loop once the shape is located
                        }
                    }

                    if (!shapeFound)
                    {
                        Console.WriteLine($"Shape \"{targetShapeName}\" was not found in any worksheet of \"{excelPath}\".");
                    }
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and display details
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
