using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace UnlockShapesByTag
{
    class Program
    {
        /// <summary>
        /// Unlocks all shapes that have a specific tag (stored in the AlternativeText property) so they can be edited
        /// when the worksheet is protected for objects.
        /// Usage: UnlockShapesByTag.exe <input.xlsx> <tagValue> [output.xlsx]
        /// </summary>
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: UnlockShapesByTag.exe <input.xlsx> <tagValue> [output.xlsx]");
                return;
            }

            string inputPath = args[0];
            string tagToUnlock = args[1];
            string outputPath = args.Length >= 3 ? args[2] : "UnlockedShapesOutput.xlsx";

            try
            {
                // Load the workbook
                Workbook workbook = new Workbook(inputPath);

                // Iterate through each worksheet
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Ensure the worksheet is protected for objects (so locked shapes cannot be edited)
                    // If the sheet is already protected, this call will re‑apply protection with the same settings.
                    sheet.Protect(ProtectionType.Objects);

                    // Iterate through all shapes in the worksheet
                    ShapeCollection shapes = sheet.Shapes;
                    for (int i = 0; i < shapes.Count; i++)
                    {
                        Shape shape = shapes[i];

                        // The tag is stored in the AlternativeText property.
                        // Compare it with the user‑provided tag value (case‑sensitive).
                        if (shape.AlternativeText != null && shape.AlternativeText.Equals(tagToUnlock, StringComparison.Ordinal))
                        {
                            // Unlock the shape so it can be edited even when the sheet is protected.
                            shape.IsLocked = false;

                            Console.WriteLine($"Unlocked shape '{shape.Name}' (Index {i}) on sheet '{sheet.Name}'.");
                        }
                    }
                }

                // Save the modified workbook
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}