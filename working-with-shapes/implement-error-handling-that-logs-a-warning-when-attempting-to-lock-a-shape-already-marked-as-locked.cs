using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeLockDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            const string outputPath = "ShapeLockDemo.xlsx";

            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add a rectangle shape to the worksheet
                // Parameters: upper left row, upper left column, upper left offset X, upper left offset Y, width, height
                Shape rect = sheet.Shapes.AddRectangle(2, 1, 0, 0, 100, 50);
                rect.Name = "DemoRectangle";

                // First attempt to lock the shape
                LockShape(rect);

                // Second attempt – shape is already locked, should trigger warning
                LockShape(rect);

                // Save the workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Log any unexpected exception
                Console.WriteLine($"[ERROR] Unexpected exception: {ex.Message}");
            }
        }

        /// <summary>
        /// Attempts to lock the specified shape. If the shape is already locked,
        /// a warning is logged instead of throwing an exception.
        /// </summary>
        /// <param name="shape">The shape to lock.</param>
        private static void LockShape(Shape shape)
        {
            if (shape == null)
            {
                Console.WriteLine("[WARNING] Attempted to lock a null shape reference.");
                return;
            }

            try
            {
                // Check current lock status before setting it.
                if (shape.IsLocked)
                {
                    Console.WriteLine($"[WARNING] Shape '{shape.Name}' is already locked.");
                }
                else
                {
                    shape.IsLocked = true;
                    Console.WriteLine($"Shape '{shape.Name}' has been locked successfully.");
                }
            }
            catch (Exception ex)
            {
                // Log a warning but allow the program to continue.
                Console.WriteLine($"[WARNING] Failed to lock shape '{shape.Name}': {ex.Message}");
            }
        }
    }
}