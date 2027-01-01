// Title: Change a star auto shape's point count by editing ShapeGuide values with Aspose.Cells for .NET
// Common Searches: how to set number of points on a star shape using Aspose.Cells C# | Aspose.Cells modify ShapeGuide adjustment for auto shape geometry | C# code to change star auto shape point count in an Excel workbook | update ShapeAdjustValues for a star shape in Aspose.Cells | add custom shape guide to an auto shape with Aspose.Cells .NET
// Tags: adjust ShapeGuide values Aspose.Cells | modify star auto shape point count | geometry.ShapeAdjustValues C# example | add custom shape guide Aspose.Cells | edit auto shape geometry Excel .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a workbook, inserts a 10‑point star auto shape, reads its Geometry.ShapeAdjustValues, changes the first guide to set the star to 7 points (or adds a new guide if none exist), prints the adjustment values before and after the change, and saves the file as StarShapeAdjustDemo.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a 10‑point star auto shape
            Shape starShape = worksheet.Shapes.AddAutoShape(AutoShapeType.Star10, 5, 5, 0, 0, 200, 200);

            // Access the geometry of the shape
            Geometry geometry = starShape.Geometry;

            // Display initial adjustment values
            Console.WriteLine("Initial ShapeAdjustValues:");
            foreach (ShapeGuide guide in geometry.ShapeAdjustValues)
            {
                Console.WriteLine($"  Value: {guide.Value}");
            }

            // Modify the first guide (controls star points) or add a new one if none exist
            if (geometry.ShapeAdjustValues.Count > 0)
            {
                geometry.ShapeAdjustValues[0].Value = 7; // Set to 7 points
                Console.WriteLine("\nModified first adjust value to 7 points.");
            }
            else
            {
                geometry.ShapeAdjustValues.Add("StarPoints", 7);
                Console.WriteLine("\nAdded guide 'StarPoints' with value 7.");
            }

            // Display adjustment values after modification
            Console.WriteLine("\nShapeAdjustValues after modification:");
            foreach (ShapeGuide guide in geometry.ShapeAdjustValues)
            {
                Console.WriteLine($"  Value: {guide.Value}");
            }

            // Save the workbook to a file
            string outputPath = "StarShapeAdjustDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"\nWorkbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
