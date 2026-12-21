// Title: How to enumerate child shapes inside a GroupShape with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# list shapes inside a grouped shape in Excel | Get individual shapes from a GroupShape using Aspose.Cells .NET API | Iterate over grouped shapes in a worksheet with Aspose.Cells for .NET | Retrieve child shape properties from a GroupShape in C# Aspose.Cells | Enumerate components of an Excel GroupShape programmatically
// Tags: Aspose.Cells GetGroupedShapes method | enumerate child shapes Aspose.Cells | group shape handling Aspose.Cells .NET | Excel shape grouping API Aspose.Cells | C# Aspose.Cells shape enumeration

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupShapeEnumerationDemo
{
    // The example creates a workbook, adds a rectangle and an oval, groups them into a GroupShape, and then uses the GetGroupedShapes method to iterate through each child shape, outputting its properties before saving the file as XLSX.
    class Program
    {
        static void Main(string[] args)
        {
            const string outputPath = "GroupShapeEnumerationDemo.xlsx";

            try
            {
                // Ensure the output directory exists
                string outDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!string.IsNullOrEmpty(outDir) && !Directory.Exists(outDir))
                {
                    Directory.CreateDirectory(outDir);
                }

                // 1. Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Add individual shapes that will later be grouped
                // Rectangle shape
                RectangleShape rect = worksheet.Shapes.AddRectangle(
                    topRow: 2, top: 0,
                    leftColumn: 2, left: 0,
                    height: 80, width: 120);
                rect.AlternativeText = "MyRectangle";

                // Oval shape
                Oval oval = worksheet.Shapes.AddOval(
                    topRow: 5, top: 0,
                    leftColumn: 5, left: 0,
                    height: 80, width: 120);
                oval.AlternativeText = "MyOval";

                // 3. Group the shapes
                Shape[] shapesToGroup = new Shape[] { rect, oval };
                GroupShape groupShape = worksheet.Shapes.Group(shapesToGroup);
                groupShape.AlternativeText = "MyGroupShape";

                // 4. Enumerate child shapes inside the GroupShape
                Console.WriteLine("Enumerating child shapes of the group...");

                Shape[] childShapes = groupShape.GetGroupedShapes();

                if (childShapes == null || childShapes.Length == 0)
                {
                    Console.WriteLine("No child shapes were found inside the group.");
                }
                else
                {
                    for (int i = 0; i < childShapes.Length; i++)
                    {
                        Shape child = childShapes[i];
                        Console.WriteLine($"Child #{i + 1}:");
                        Console.WriteLine($"  Type            : {child.Type}");
                        Console.WriteLine($"  AlternativeText : {child.AlternativeText}");
                        Console.WriteLine($"  IsGroup         : {child.IsGroup}");
                        Console.WriteLine($"  Left            : {child.Left}");
                        Console.WriteLine($"  Top             : {child.Top}");
                        Console.WriteLine($"  Width           : {child.Width}");
                        Console.WriteLine($"  Height          : {child.Height}");
                        Console.WriteLine();
                    }
                }

                // 5. Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
