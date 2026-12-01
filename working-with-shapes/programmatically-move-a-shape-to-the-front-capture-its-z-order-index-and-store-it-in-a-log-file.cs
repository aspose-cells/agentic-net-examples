// Title: Bring an Excel shape to the front, read its Z‑order index, and log the value using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# move overlapping shape to front and get ZOrderPosition | log Excel shape Z‑order index to a text file with Aspose.Cells .NET | retrieve ZOrderPosition after ToFrontOrBack call in Aspose.Cells example | save workbook after changing shape order using Aspose.Cells for .NET | handle errors while logging shape ordering information with Aspose.Cells
// Tags: Aspose.Cells ToFrontOrBack shape ordering | Aspose.Cells ZOrderPosition retrieval C# | log shape Z‑order to file Aspose.Cells | Excel shape front layer Aspose.Cells .NET | exception handling shape order logging Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The sample loads or creates an Excel workbook, adds overlapping rectangle shapes, moves the first shape to the front with ToFrontOrBack(1), captures the updated ZOrderPosition, appends a timestamped entry with the shape name and Z‑order index to a log file, saves a modified copy of the workbook, and logs any exceptions that occur.
class Program
{
    static void Main()
    {
        // Paths for the workbook and the log file
        string workbookPath = "Sample.xlsx";
        string logPath = "ShapeZOrderLog.txt";

        try
        {
            Workbook workbook;

            // Load an existing workbook if it exists; otherwise create a new one with sample shapes
            if (File.Exists(workbookPath))
            {
                workbook = new Workbook(workbookPath);
                Console.WriteLine($"Loaded workbook \"{workbookPath}\".");
            }
            else
            {
                workbook = new Workbook();
                Worksheet ws = workbook.Worksheets[0];

                // Add two overlapping rectangle shapes for demonstration
                Shape shape1 = ws.Shapes.AddRectangle(2, 0, 2, 0, 150, 150);
                shape1.Name = "Shape1";

                Shape shape2 = ws.Shapes.AddRectangle(4, 0, 4, 0, 150, 150);
                shape2.Name = "Shape2";

                workbook.Save(workbookPath);
                Console.WriteLine($"Created sample workbook \"{workbookPath}\" with two shapes.");
            }

            Worksheet worksheet = workbook.Worksheets[0];

            // Ensure there is at least one shape to work with
            if (worksheet.Shapes.Count == 0)
            {
                Console.WriteLine("No shapes found in the worksheet. Exiting.");
                return;
            }

            // Choose the first shape as the target
            Shape targetShape = worksheet.Shapes[0];
            Console.WriteLine($"Target shape before move: Name=\"{targetShape.Name}\", ZOrder={targetShape.ZOrderPosition}");

            // Bring the shape to the front (positive order value)
            targetShape.ToFrontOrBack(1);

            // Capture the new Z‑order index
            int newZOrder = targetShape.ZOrderPosition;
            Console.WriteLine($"Target shape after move: Name=\"{targetShape.Name}\", ZOrder={newZOrder}");

            // Write the Z‑order information to the log file
            string logEntry = $"{DateTime.UtcNow:u} | Shape \"{targetShape.Name}\" Z‑order index: {newZOrder}{Environment.NewLine}";
            File.AppendAllText(logPath, logEntry);
            Console.WriteLine($"Z‑order index logged to \"{logPath}\".");

            // Save the modified workbook (optional, but useful for verification)
            string modifiedPath = "Modified_" + workbookPath;
            workbook.Save(modifiedPath);
            Console.WriteLine($"Modified workbook saved as \"{modifiedPath}\".");
        }
        catch (Exception ex)
        {
            // Log any unexpected errors
            string errorMessage = $"ERROR: {ex.Message}{Environment.NewLine}{ex.StackTrace}";
            Console.WriteLine(errorMessage);
            File.AppendAllText(logPath, $"{DateTime.UtcNow:u} | {errorMessage}{Environment.NewLine}");
        }
    }
}
