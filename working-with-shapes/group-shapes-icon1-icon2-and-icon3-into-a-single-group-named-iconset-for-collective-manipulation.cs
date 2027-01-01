// Title: Group multiple AutoShape objects into a named GroupShape (IconSet) in an Excel file using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# group three AutoShape rectangles into one shape | how to create a named GroupShape in an Excel workbook with Aspose.Cells | C# code to group shapes and set group name using Aspose.Cells | Aspose.Cells example for grouping shapes and adding a caption | saving grouped shapes to .xlsx with Aspose.Cells .NET
// Tags: group AutoShape objects Aspose.Cells | named GroupShape creation C# | Excel shape grouping Aspose.Cells | add caption to GroupShape Aspose.Cells | save grouped shapes to Xlsx Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

// The example creates a workbook, adds three rectangle AutoShape objects named Icon1, Icon2, and Icon3, groups them into a GroupShape called IconSet, assigns a caption, and saves the result as GroupedIcons.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (or load an existing one)
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];

            // Get the shape collection of the worksheet
            ShapeCollection shapes = sheet.Shapes;

            // Add three sample shapes that will act as Icon1, Icon2 and Icon3
            // Parameters: topRow, top, leftColumn, left, height, width
            Shape icon1 = shapes.AddAutoShape(AutoShapeType.Rectangle, 2, 0, 2, 0, 60, 60);
            Shape icon2 = shapes.AddAutoShape(AutoShapeType.Rectangle, 2, 0, 6, 0, 60, 60);
            Shape icon3 = shapes.AddAutoShape(AutoShapeType.Rectangle, 2, 0, 10, 0, 60, 60);

            // Assign identifiable names to the individual shapes
            icon1.Name = "Icon1";
            icon2.Name = "Icon2";
            icon3.Name = "Icon3";

            // Optional: give each shape a different fill color so the result is visible
            icon1.Fill.FillType = FillType.Solid;
            icon1.Fill.SolidFill.Color = System.Drawing.Color.LightCoral;

            icon2.Fill.FillType = FillType.Solid;
            icon2.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;

            icon3.Fill.FillType = FillType.Solid;
            icon3.Fill.SolidFill.Color = System.Drawing.Color.LightSkyBlue;

            // Group the three shapes together
            Shape[] shapesToGroup = new Shape[] { icon1, icon2, icon3 };
            GroupShape iconSetGroup = shapes.Group(shapesToGroup);

            // Name the group shape
            iconSetGroup.Name = "IconSet";

            // Optionally set a caption for the group (visible when selected)
            iconSetGroup.Text = "Icon Set";

            // Save the workbook to a file
            string outputPath = "GroupedIcons.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);

            Console.WriteLine($"Shapes grouped successfully. Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred while grouping shapes:");
            Console.WriteLine(ex.Message);
        }
    }
}
