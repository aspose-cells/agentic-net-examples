// Title: How to group three rectangle shapes into a named GroupShape in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# group multiple shapes into a single GroupShape | set a custom name for a GroupShape in an Aspose.Cells workbook | combine rectangle shapes and assign a group name with Aspose.Cells .NET | create a composite shape from several rectangles using the Aspose.Cells API | save grouped shapes to an XLSX file with Aspose.Cells C#
// Tags: Aspose.Cells group shape API | named GroupShape in Excel workbook | composite rectangle shape creation | C# shape collection manipulation | export grouped shapes to XLSX

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a new workbook, adds three rectangle shapes to the first worksheet, groups them into a GroupShape, assigns a descriptive Name along with Placement, Text, and AlternativeText properties, and saves the workbook as GroupedShapes.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];

            // Access the shape collection of the worksheet
            ShapeCollection shapes = sheet.Shapes;

            // Add three rectangle shapes to the worksheet
            // Parameters: upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height (pixels), width (pixels)
            Shape rect1 = shapes.AddRectangle(2, 0, 2, 0, 80, 120);
            Shape rect2 = shapes.AddRectangle(6, 0, 5, 0, 80, 120);
            Shape rect3 = shapes.AddRectangle(10, 0, 8, 0, 80, 120);

            // Optional: give each rectangle some visible text
            rect1.Text = "Rect1";
            rect2.Text = "Rect2";
            rect3.Text = "Rect3";

            // Group the three shapes into a composite object
            Shape[] shapeArray = new Shape[] { rect1, rect2, rect3 };
            GroupShape group = shapes.Group(shapeArray);

            // Assign a descriptive name to the group for later reference
            group.Name = "MyCompositeGroup";

            // Optional: set additional properties on the group
            group.Placement = PlacementType.FreeFloating;
            group.Text = "Composite Shape";
            group.AlternativeText = "Group of three rectangles";

            // Save the workbook to a file
            string outputPath = Path.Combine(Environment.CurrentDirectory, "GroupedShapes.xlsx");
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine("Workbook successfully saved to: " + outputPath);
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
