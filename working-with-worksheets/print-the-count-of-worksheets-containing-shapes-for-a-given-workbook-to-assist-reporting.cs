using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace WorksheetShapeCounter
{
    class Program
    {
        /// <summary>
        /// Entry point of the application.
        /// Expects a single optional argument: the path to the Excel workbook.
        /// If no argument is supplied, it attempts to load "sample.xlsx" from the current directory.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Determine the workbook file to process
            string workbookPath = args.Length > 0 ? args[0] : "sample.xlsx";

            if (!File.Exists(workbookPath))
            {
                Console.Error.WriteLine($"Error: The file \"{workbookPath}\" does not exist.");
                Environment.Exit(1);
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(workbookPath);

                // Compute the number of worksheets that contain at least one shape
                int worksheetsWithShapes = CountWorksheetsContainingShapes(workbook);

                // Output the result
                Console.WriteLine($"Worksheets containing shapes: {worksheetsWithShapes}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"An exception occurred while processing the workbook: {ex.Message}");
                Environment.Exit(1);
            }
        }

        /// <summary>
        /// Counts how many worksheets in the supplied workbook have one or more shapes.
        /// </summary>
        /// <param name="workbook">The Aspose.Cells Workbook instance.</param>
        /// <returns>The count of worksheets that contain shapes.</returns>
        private static int CountWorksheetsContainingShapes(Workbook workbook)
        {
            if (workbook == null) throw new ArgumentNullException(nameof(workbook));

            int count = 0;

            // Iterate through each worksheet in the workbook
            foreach (Worksheet sheet in workbook.Worksheets)
            {
                // The Shapes collection is always instantiated; check its Count property
                if (sheet.Shapes != null && sheet.Shapes.Count > 0)
                {
                    count++;
                }
            }

            return count;
        }
    }
}