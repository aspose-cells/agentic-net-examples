using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace RemoveShapesFromEmptyWorksheets
{
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: RemoveShapesFromEmptyWorksheets <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Determine if the worksheet is empty (no data cells)
                    // MaxDataRow and MaxDataColumn return -1 when there is no data.
                    bool isEmpty = sheet.Cells.MaxDataRow == -1 && sheet.Cells.MaxDataColumn == -1;

                    if (isEmpty)
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" is empty. Removing all shapes.");

                        ShapeCollection shapes = sheet.Shapes;

                        // Remove shapes starting from the last index to avoid shifting issues
                        for (int i = shapes.Count - 1; i >= 0; i--)
                        {
                            try
                            {
                                shapes.RemoveAt(i);
                            }
                            catch (Exception ex)
                            {
                                Console.WriteLine($"Failed to remove shape at index {i} in worksheet \"{sheet.Name}\": {ex.Message}");
                            }
                        }
                    }
                    else
                    {
                        Console.WriteLine($"Worksheet \"{sheet.Name}\" contains data. Shapes are left untouched.");
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Processing complete. Saved workbook to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error processing workbook: {ex.Message}");
            }
        }
    }
}