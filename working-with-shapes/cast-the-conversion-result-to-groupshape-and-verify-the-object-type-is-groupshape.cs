// Title: How to cast a generic object to GroupShape and verify its type using Aspose.Cells for .NET (C#)
// Common Searches: C# cast object to GroupShape in Aspose.Cells and check type | using 'is' operator to confirm GroupShape after grouping shapes Aspose.Cells | safe casting with 'as' operator for GroupShape returned by ShapeCollection.Group | verify grouped shape type before modifying properties Aspose.Cells C# | example of grouping rectangle shapes and type checking GroupShape in .NET
// Tags: group shapes to GroupShape Aspose.Cells C# | type checking GroupShape object Aspose.Cells | casting object to GroupShape using is operator | safe cast to GroupShape with as operator | modify GroupShape properties after verification

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace AsposeCellsGroupShapeDemo
{
    // The example creates a workbook, adds two rectangle shapes, groups them into a GroupShape, then treats the result as a generic object. It demonstrates type verification using the 'is' operator and safe casting with the 'as' operator, updates the group's properties, and saves the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the ShapeCollection from the worksheet
                ShapeCollection shapes = worksheet.Shapes;

                // Add two rectangle shapes to the worksheet
                // Parameters: upperLeftRow, top, upperLeftColumn, left, height, width
                Shape rect1 = shapes.AddRectangle(2, 0, 2, 0, 80, 120);
                rect1.Name = "Rect1";
                rect1.Placement = PlacementType.FreeFloating;

                Shape rect2 = shapes.AddRectangle(6, 0, 6, 0, 80, 120);
                rect2.Name = "Rect2";
                rect2.Placement = PlacementType.FreeFloating;

                // Group the two shapes using the ShapeCollection.Group method
                // This method returns a GroupShape instance
                GroupShape groupedShape = shapes.Group(new Shape[] { rect1, rect2 });

                // Save the workbook to verify the visual result
                string outputPath = "GroupShapeDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to {outputPath}");

                // ------------------------------------------------------------
                // Cast the conversion result to GroupShape and verify its type
                // ------------------------------------------------------------

                // The method already returns GroupShape, but for demonstration,
                // we treat it as an object and perform casting/verification.
                object conversionResult = groupedShape; // simulate a generic result

                // Verify using the 'is' operator
                if (conversionResult is GroupShape)
                {
                    Console.WriteLine("Verification passed: conversionResult is a GroupShape (using 'is').");
                }
                else
                {
                    Console.WriteLine("Verification failed: conversionResult is NOT a GroupShape (using 'is').");
                }

                // Cast using the 'as' operator and check for null
                GroupShape castedGroup = conversionResult as GroupShape;
                if (castedGroup != null)
                {
                    Console.WriteLine("Casting succeeded: conversionResult casted to GroupShape (using 'as').");
                    // Additional demonstration: modify a property of the group
                    castedGroup.Name = "MyGroupedShape";
                    castedGroup.Placement = PlacementType.FreeFloating;
                }
                else
                {
                    Console.WriteLine("Casting failed: conversionResult could not be cast to GroupShape (using 'as').");
                }

                // Save again to reflect any changes made to the group
                string updatedPath = "GroupShapeDemo_Updated.xlsx";
                workbook.Save(updatedPath);
                Console.WriteLine($"Updated workbook saved to {updatedPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
