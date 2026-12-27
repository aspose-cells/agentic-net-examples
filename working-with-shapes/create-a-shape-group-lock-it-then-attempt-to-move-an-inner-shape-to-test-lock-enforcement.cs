using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeGroupLockDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add two rectangle shapes to the worksheet
                Shape rect1 = sheet.Shapes.AddRectangle(1, 0, 0, 100, 100, 100);
                rect1.Name = "Rect1";

                Shape rect2 = sheet.Shapes.AddRectangle(2, 0, 150, 100, 100, 100);
                rect2.Name = "Rect2";

                Console.WriteLine("Initial positions:");
                PrintShapeInfo(rect1);
                PrintShapeInfo(rect2);

                // Lock the shapes to prevent moving them
                // Locking the Move property stops shapes from being moved
                rect1.SetLockedProperty(ShapeLockType.Move, true);
                rect2.SetLockedProperty(ShapeLockType.Move, true);
                Console.WriteLine("\nShapes locked (Move = true).");

                // Attempt to move one of the shapes programmatically
                Console.WriteLine("\nAttempting to move Rect1 (should be ignored because it is locked)...");
                int originalLeft = rect1.Left;
                int originalTop = rect1.Top;

                // Try to change position
                rect1.Left += 200;
                rect1.Top += 200;

                // Verify whether the position actually changed
                Console.WriteLine("After move attempt:");
                PrintShapeInfo(rect1);

                // Save the workbook
                string outFile = "ShapeGroupLockDemo.xlsx";

                // Ensure the directory exists
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outFile));
                if (!Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                workbook.Save(outFile);
                Console.WriteLine($"\nWorkbook saved to '{outFile}'.");
                Console.WriteLine("Open the file in Excel and try to move the shapes manually – they will be locked.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        static void PrintShapeInfo(Shape shape)
        {
            Console.WriteLine($"{shape.Name}: Left={shape.Left}, Top={shape.Top}, Width={shape.Width}, Height={shape.Height}");
        }
    }
}