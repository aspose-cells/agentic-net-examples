using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UnlockAllShapesOnOpen
{
    class Program
    {
        /// <summary>
        /// Entry point of the console application.
        /// The program expects two command‑line arguments:
        ///   1. Path to the source Excel file.
        ///   2. Path where the unlocked workbook should be saved.
        /// It loads the workbook, iterates through every worksheet and every shape,
        /// and sets the shape's locked state to false. Finally it saves the workbook.
        /// </summary>
        /// <param name="args">Command‑line arguments.</param>
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: UnlockAllShapesOnOpen <input.xlsx> <output.xlsx>");
                return;
            }

            string inputPath = args[0];
            string outputPath = args[1];

            try
            {
                // Load the workbook. No special load options are required for edit mode.
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the collection of shapes on the current worksheet.
                    ShapeCollection shapes = sheet.Shapes;

                    // Unlock each shape.
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];

                        // The Shape class exposes the IsLocked property (bool) that controls
                        // whether the shape is locked when the worksheet is protected.
                        // Setting it to false ensures the shape can be edited.
                        shape.IsLocked = false;

                        // Optional: clear any protection that might be applied at the shape level.
                        // Some versions expose a "Locked" property; if present, set it as well.
                        // shape.Locked = false; // Uncomment if your version uses this name.
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"All shapes have been unlocked and workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}