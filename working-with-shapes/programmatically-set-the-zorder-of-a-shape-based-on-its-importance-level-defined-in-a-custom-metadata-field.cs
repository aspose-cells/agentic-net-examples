using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderByImportance
{
    class Program
    {
        // Path to the source workbook. Change as needed.
        private const string InputFile = "input.xlsx";
        // Path to the resulting workbook.
        private const string OutputFile = "output.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // Ensure the license is set if you have one.
                // License license = new License();
                // license.SetLicense("Aspose.Cells.lic");

                // Load or create a workbook.
                Workbook workbook = LoadOrCreateWorkbook();

                // Process each worksheet.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Console.WriteLine($"Processing worksheet: {sheet.Name}");
                    AdjustShapeZOrderByImportance(sheet);
                }

                // Save the modified workbook.
                workbook.Save(OutputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{OutputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <summary>
        /// Loads the workbook from <see cref="InputFile"/> if it exists,
        /// otherwise creates a new workbook with sample shapes that contain
        /// an importance level stored in the AlternativeText property.
        /// </summary>
        private static Workbook LoadOrCreateWorkbook()
        {
            if (File.Exists(InputFile))
            {
                Console.WriteLine($"Loading workbook from '{InputFile}'.");
                return new Workbook(InputFile);
            }

            Console.WriteLine($"Input file '{InputFile}' not found. Creating a sample workbook.");
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];
            ws.Name = "Sample";

            // Add three shapes with different importance levels.
            // Importance is stored in AlternativeText as "High", "Medium", "Low".
            Shape high = ws.Shapes.AddRectangle(5, 5, 100, 100, 0, 0);
            high.AlternativeText = "High";
            high.Name = "HighImportance";
            high.Fill.FillType = FillType.Solid;
            high.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;

            Shape medium = ws.Shapes.AddRectangle(30, 30, 100, 100, 0, 0);
            medium.AlternativeText = "Medium";
            medium.Name = "MediumImportance";
            medium.Fill.FillType = FillType.Solid;
            medium.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;

            Shape low = ws.Shapes.AddRectangle(55, 55, 100, 100, 0, 0);
            low.AlternativeText = "Low";
            low.Name = "LowImportance";
            low.Fill.FillType = FillType.Solid;
            low.Fill.SolidFill.Color = System.Drawing.Color.LightBlue;

            // Save the sample so the user can see the original ordering.
            wb.Save(InputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Sample workbook created and saved as '{InputFile}'.");
            return wb;
        }

        /// <summary>
        /// Adjusts the Z‑order of all shapes on the given worksheet based on the
        /// importance level stored in each shape's AlternativeText property.
        /// Higher importance => front (ZOrderPosition = 0).
        /// </summary>
        /// <param name="sheet">Worksheet to process.</param>
        private static void AdjustShapeZOrderByImportance(Worksheet sheet)
        {
            // Map textual importance to numeric priority.
            // Higher numeric value means higher importance.
            Dictionary<string, int> importanceMap = new Dictionary<string, int>(StringComparer.OrdinalIgnoreCase)
            {
                { "High", 3 },
                { "Medium", 2 },
                { "Low", 1 }
            };

            // Collect shapes together with their computed priority.
            List<(Shape shape, int priority)> shapeList = new List<(Shape, int)>();

            foreach (Shape shape in sheet.Shapes)
            {
                string altText = shape.AlternativeText?.Trim() ?? string.Empty;
                int priority = 0; // Default priority for undefined importance.

                if (importanceMap.TryGetValue(altText, out int mapped))
                {
                    priority = mapped;
                }
                else
                {
                    // Attempt to parse numeric importance (e.g., "5").
                    if (int.TryParse(altText, out int numeric))
                    {
                        priority = numeric;
                    }
                    else
                    {
                        Console.WriteLine($"Shape '{shape.Name}' has no recognizable importance metadata. Treated as lowest priority.");
                    }
                }

                shapeList.Add((shape, priority));
                Console.WriteLine($"Found shape '{shape.Name}' with importance '{altText}' (priority {priority}).");
            }

            // Sort shapes by priority descending (high -> low). If equal priority,
            // preserve original order to avoid unpredictable changes.
            shapeList.Sort((a, b) =>
            {
                int cmp = b.priority.CompareTo(a.priority);
                return cmp != 0 ? cmp : a.shape.ZOrderPosition.CompareTo(b.shape.ZOrderPosition);
            });

            // Assign ZOrderPosition: 0 = frontmost.
            for (int i = 0; i < shapeList.Count; i++)
            {
                Shape shape = shapeList[i].shape;
                int newZ = i;
                if (shape.ZOrderPosition != newZ)
                {
                    shape.ZOrderPosition = newZ;
                    Console.WriteLine($"Set ZOrderPosition of shape '{shape.Name}' to {newZ} (priority {shapeList[i].priority}).");
                }
            }
        }
    }
}