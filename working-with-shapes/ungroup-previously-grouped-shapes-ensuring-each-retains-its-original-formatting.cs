using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UngroupShapesDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input and output file paths (adjust as needed)
            string inputPath = "GroupedShapes.xlsx";
            string outputPath = "UngroupedShapes.xlsx";

            // Verify that the input file exists
            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" not found.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);
                Console.WriteLine($"Workbook \"{inputPath}\" loaded successfully.");

                // Iterate through each worksheet in the workbook
                foreach (Worksheet worksheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {worksheet.Name}");

                    // Collect all group shapes first to avoid modifying the collection while iterating
                    List<GroupShape> groupShapes = new List<GroupShape>();

                    foreach (Shape shape in worksheet.Shapes)
                    {
                        // Grouped shapes are represented by the GroupShape class
                        if (shape is GroupShape groupShape)
                        {
                            groupShapes.Add(groupShape);
                            Console.WriteLine($"  Found grouped shape: \"{groupShape.Name}\"");
                        }
                    }

                    // Ungroup each collected group shape
                    foreach (GroupShape groupShape in groupShapes)
                    {
                        try
                        {
                            // Ungrouping retains the original formatting of the child shapes automatically
                            groupShape.Ungroup();
                            Console.WriteLine($"  Ungrouped shape: \"{groupShape.Name}\"");
                        }
                        catch (Exception ex)
                        {
                            Console.WriteLine($"  Failed to ungroup shape \"{groupShape.Name}\": {ex.Message}");
                        }
                    }

                    // Clear the temporary list for the next worksheet
                    groupShapes.Clear();
                }

                // Save the modified workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved with ungrouped shapes to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}