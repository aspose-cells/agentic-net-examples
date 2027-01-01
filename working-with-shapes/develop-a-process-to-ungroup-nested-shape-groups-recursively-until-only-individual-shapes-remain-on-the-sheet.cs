using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsUngroupShapes
{
    class Program
    {
        static void Main(string[] args)
        {
            // Paths for input and output workbooks
            string inputPath = "input.xlsx";
            string outputPath = "output_ungrouped.xlsx";

            try
            {
                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file \"{inputPath}\" not found.");
                    return;
                }

                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Process each worksheet in the workbook
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {sheet.Name}");
                    RecursivelyUngroupShapeGroups(sheet);
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Ungrouping completed. Saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }

        /// <summary>
        /// Recursively ungroups all nested shape groups on the specified worksheet
        /// until only individual (non‑group) shapes remain.
        /// </summary>
        /// <param name="sheet">The worksheet to process.</param>
        private static void RecursivelyUngroupShapeGroups(Worksheet sheet)
        {
            bool foundGroup;
            do
            {
                foundGroup = false;

                // Copy current shapes to a temporary list because the collection will change
                // when groups are ungrouped.
                List<Shape> currentShapes = new List<Shape>();
                foreach (Shape shape in sheet.Shapes)
                {
                    currentShapes.Add(shape);
                }

                // Examine each shape; if it is a group, ungroup it.
                foreach (Shape shape in currentShapes)
                {
                    if (shape is GroupShape groupShape)
                    {
                        try
                        {
                            // Number of shapes inside the group before ungrouping
                            int innerCount = groupShape.GetGroupedShapes().Length;

                            // Ungroup removes the group shape and adds its inner shapes to the sheet.
                            groupShape.Ungroup();

                            Console.WriteLine($"Ungrouped a group shape on sheet \"{sheet.Name}\". Contained shapes: {innerCount}");

                            // Mark that we need another pass because newly ungrouped shapes
                            // might themselves be groups (nested groups).
                            foundGroup = true;
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"Failed to ungroup a shape on sheet \"{sheet.Name}\": {ex.Message}");
                        }
                    }
                }

                // If any group was ungrouped, the loop repeats to catch newly exposed groups.
            } while (foundGroup);
        }
    }
}