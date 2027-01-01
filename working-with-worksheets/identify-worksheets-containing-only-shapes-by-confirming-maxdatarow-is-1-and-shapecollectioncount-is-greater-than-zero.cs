using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace IdentifyShapeOnlyWorksheets
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects a single argument: the path to the Excel file to be examined.
        /// The program lists all worksheet names that contain only shapes
        /// (i.e., no cell data) by checking that MaxDataRow == -1 and that the
        /// worksheet's ShapeCollection has at least one shape.
        /// </summary>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args == null || args.Length != 1)
            {
                Console.WriteLine("Usage: IdentifyShapeOnlyWorksheets <path-to-excel-file>");
                return;
            }

            string filePath = args[0];

            // Verify that the file exists
            if (!System.IO.File.Exists(filePath))
            {
                Console.WriteLine($"Error: The file \"{filePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(filePath);

                // List to hold names of worksheets that meet the criteria
                List<string> shapeOnlyWorksheets = new List<string>();

                // Iterate through all worksheets
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    Worksheet worksheet = workbook.Worksheets[i];

                    // MaxDataRow returns -1 when there is no cell containing data
                    int maxDataRow = worksheet.Cells.MaxDataRow;

                    // ShapeCollection.Count gives the number of shapes on the worksheet
                    int shapeCount = worksheet.Shapes.Count;

                    // Identify worksheets that have no data but have at least one shape
                    if (maxDataRow == -1 && shapeCount > 0)
                    {
                        shapeOnlyWorksheets.Add(worksheet.Name);
                    }
                }

                // Output the results
                Console.WriteLine("Worksheets containing only shapes (no cell data):");
                if (shapeOnlyWorksheets.Count == 0)
                {
                    Console.WriteLine("  None found.");
                }
                else
                {
                    foreach (string name in shapeOnlyWorksheets)
                    {
                        Console.WriteLine($"  - {name}");
                    }
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions and display a meaningful message
                Console.WriteLine($"An error occurred while processing the workbook: {ex.Message}");
                Console.WriteLine("Stack Trace:");
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}