using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        const string outputPath = "UngroupedShapes.xlsx";

        try
        {
            // 1. Create a new workbook and get the first worksheet.
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // 2. Add a rectangle and an oval shape.
            //    Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
            RectangleShape rectShape = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 60, 100);
            Oval ovalShape = worksheet.Shapes.AddOval(5, 0, 5, 0, 80, 120);

            // Optional names for later retrieval.
            rectShape.Name = "MyRectangle";
            ovalShape.Name = "MyOval";

            // 3. Group the two shapes.
            Shape[] shapesToGroup = new Shape[] { rectShape, ovalShape };
            GroupShape groupShape = worksheet.Shapes.Group(shapesToGroup);
            Console.WriteLine($"Created group shape: Name = {groupShape.Name}, IsGroup = {groupShape.IsGroup}");

            // 4. Ungroup the group shape.
            if (groupShape.IsGroup)
            {
                groupShape.Ungroup(); // Ungroup returns void.
                Console.WriteLine("Group shape ungrouped.");

                // Retrieve the individual shapes by their names.
                Shape[] individualShapes = new Shape[]
                {
                    worksheet.Shapes["MyRectangle"],
                    worksheet.Shapes["MyOval"]
                };

                // 5. Shift each shape's position.
                int horizontalShift = 30; // points
                int verticalShift = 20;   // points

                foreach (Shape shape in individualShapes)
                {
                    shape.Left += horizontalShift;
                    shape.Top += verticalShift;
                    Console.WriteLine($"Shape '{shape.Name}' new position: Left = {shape.Left}, Top = {shape.Top}");
                }
            }
            else
            {
                Console.WriteLine("The shape retrieved is not a group; cannot ungroup.");
            }

            // 6. Save the workbook.
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}