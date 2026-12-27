// Title: Move an Excel shape to the front, capture its Z‑order index, and log the details using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells move shape to front and retrieve Z order index | How to log shape Z‑order position after reordering a worksheet with Aspose.Cells | Aspose.Cells ToFrontOrBack example for bringing a shape forward and getting its index | Record shape Z‑order index to a file using Aspose.Cells in .NET | Add a default rectangle shape when none exist with Aspose.Cells C#
// Tags: Aspose.Cells ToFrontOrBack shape ordering | Aspose.Cells get shape Z‑order index | Aspose.Cells log shape details C# | Aspose.Cells add rectangle shape if missing | Aspose.Cells save workbook after shape manipulation

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeZOrderLogger
{
    // The example loads or creates an Excel workbook, ensures a shape exists on the first worksheet (adding a rectangle if needed), moves the shape to the front with ToFrontOrBack(1000), determines its Z‑order index by scanning the worksheet's Shapes collection, appends a timestamped entry with workbook path, shape name, and index to a log file, saves the modified workbook, and logs any errors.
    class Program
    {
        /// <param name="args">
        /// args[0] (optional) – full path to the source Excel file.
        /// args[1] (optional) – full path to the log file. If omitted, "ShapeZOrder.log" will be created in the executable folder.
        /// </param>
        static void Main(string[] args)
        {
            // -----------------------------------------------------------------
            // 1. Resolve input workbook path and log file path
            // -----------------------------------------------------------------
            string workbookPath = args.Length > 0 ? args[0] : "InputWorkbook.xlsx";
            string logPath = args.Length > 1 ? args[1] : "ShapeZOrder.log";

            try
            {
                // -----------------------------------------------------------------
                // 2. Load or create a workbook
                // -----------------------------------------------------------------
                Workbook workbook;
                if (File.Exists(workbookPath))
                {
                    workbook = new Workbook(workbookPath);
                    Console.WriteLine($"Loaded workbook from \"{workbookPath}\".");
                }
                else
                {
                    workbook = new Workbook();
                    Console.WriteLine($"Workbook file not found. Created a new workbook.");
                }

                // -----------------------------------------------------------------
                // 3. Get the first worksheet (or create one if none)
                // -----------------------------------------------------------------
                Worksheet worksheet = workbook.Worksheets[0];
                if (worksheet == null)
                {
                    worksheet = workbook.Worksheets[workbook.Worksheets.Add()];
                }

                // -----------------------------------------------------------------
                // 4. Ensure there is at least one shape to work with.
                //    If the worksheet has no shapes, add a rectangle shape.
                // -----------------------------------------------------------------
                Shape targetShape;
                if (worksheet.Shapes.Count == 0)
                {
                    // AddRectangle(int upperLeftRow, int upperLeftColumn, int top, int left, int height, int width)
                    targetShape = worksheet.Shapes.AddRectangle(2, 2, 0, 0, 100, 200);
                    targetShape.Name = "DemoRectangle";
                    targetShape.AlternativeText = "Rectangle added by ShapeZOrderLogger.";
                    Console.WriteLine("No existing shapes found. Added a demo rectangle shape.");
                }
                else
                {
                    // Use the first shape in the collection as the target
                    targetShape = worksheet.Shapes[0];
                    Console.WriteLine($"Using existing shape \"{targetShape.Name}\" (index 0) as target.");
                }

                // -----------------------------------------------------------------
                // 5. Move the shape to the front of the Z‑order.
                //    The ToFrontOrBack method moves the shape relative to its current
                //    position. Supplying a large positive number guarantees it ends up
                //    at the front.
                // -----------------------------------------------------------------
                targetShape.ToFrontOrBack(1000);
                Console.WriteLine($"Shape \"{targetShape.Name}\" moved to front.");

                // -----------------------------------------------------------------
                // 6. Determine the Z‑order index.
                //    In Aspose.Cells the Z‑order corresponds to the shape's position
                //    inside the Shapes collection (0 = back, Count‑1 = front).
                // -----------------------------------------------------------------
                int zOrderIndex = -1;
                for (int i = 0; i < worksheet.Shapes.Count; i++)
                {
                    if (ReferenceEquals(worksheet.Shapes[i], targetShape))
                    {
                        zOrderIndex = i;
                        break;
                    }
                }

                if (zOrderIndex == -1)
                {
                    throw new InvalidOperationException("Failed to locate the shape after reordering.");
                }

                Console.WriteLine($"Captured Z‑order index: {zOrderIndex}");

                // -----------------------------------------------------------------
                // 7. Write the information to the log file.
                // -----------------------------------------------------------------
                string logEntry = $"{DateTime.UtcNow:O}\tWorkbook: {Path.GetFullPath(workbookPath)}\tShape: {targetShape.Name}\tZOrderIndex: {zOrderIndex}{Environment.NewLine}";
                File.AppendAllText(logPath, logEntry);
                Console.WriteLine($"Log entry written to \"{logPath}\".");

                // -----------------------------------------------------------------
                // 8. (Optional) Save the workbook to reflect any changes.
                // -----------------------------------------------------------------
                string outputPath = Path.Combine(Path.GetDirectoryName(workbookPath) ?? Environment.CurrentDirectory, "OutputWorkbook.xlsx");
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                // -----------------------------------------------------------------
                // 9. Ensure any unexpected error is reported and also logged.
                // -----------------------------------------------------------------
                string errorMessage = $"ERROR [{DateTime.UtcNow:O}]: {ex.Message}{Environment.NewLine}{ex.StackTrace}{Environment.NewLine}";
                Console.Error.WriteLine(errorMessage);
                try
                {
                    File.AppendAllText(logPath, errorMessage);
                }
                catch
                {
                    // Swallow any secondary logging errors to avoid masking the original exception.
                }

                // Exit with non‑zero code to indicate failure.
                Environment.Exit(1);
            }
        }
    }
}
