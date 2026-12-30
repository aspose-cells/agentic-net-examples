using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UnlockWordArtWatermark
{
    class Program
    {
        /// <summary>
        /// Unlocks a locked WordArt watermark in an existing workbook so that users can edit it.
        /// The program:
        ///   1. Loads a workbook from a file (if it exists).
        ///   2. Scans all worksheets and their shape collections.
        ///   3. Identifies WordArt shapes (Shape.IsWordArt == true).
        ///   4. Clears the locked properties that prevent selection, adjustment and movement.
        ///   5. Saves the modified workbook to a new file.
        /// </summary>
        /// <param name="args">
        /// args[0] - Path to the source workbook (required).
        /// args[1] - Path to the destination workbook (optional, defaults to "UnlockedWatermark.xlsx").
        /// </param>
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: UnlockWordArtWatermark <sourceWorkbookPath> [destinationWorkbookPath]");
                return;
            }

            string sourcePath = args[0];
            string destPath = args.Length > 1 ? args[1] : "UnlockedWatermark.xlsx";

            // Ensure the source file exists before attempting to load it
            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source file \"{sourcePath}\" does not exist.");
                return;
            }

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(sourcePath);
                Console.WriteLine($"Workbook loaded from \"{sourcePath}\".");

                bool anyUnlocked = false;

                // Iterate through all worksheets
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    ShapeCollection shapes = sheet.Shapes;

                    // Iterate through each shape in the worksheet
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];

                        // Process only WordArt shapes
                        if (shape.IsWordArt)
                        {
                            Console.WriteLine($"Found WordArt shape \"{shape.Name}\" on sheet \"{sheet.Name}\".");

                            // Unlock the properties that are commonly available across Aspose.Cells versions
                            shape.SetLockedProperty(ShapeLockType.Selection, false);
                            shape.SetLockedProperty(ShapeLockType.AdjustHandles, false);
                            shape.SetLockedProperty(ShapeLockType.Move, false);

                            // Ensure the shape itself is not locked
                            shape.IsLocked = false;

                            anyUnlocked = true;
                            Console.WriteLine($"Unlocked shape \"{shape.Name}\".");
                        }
                    }
                }

                if (!anyUnlocked)
                {
                    Console.WriteLine("No WordArt shapes were found in the workbook.");
                }

                // Save the modified workbook
                workbook.Save(destPath);
                Console.WriteLine($"Workbook saved with unlocked watermark to \"{destPath}\".");
            }
            catch (Exception ex)
            {
                // Report any errors without swallowing them
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}