using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupTextboxWithShapes
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Get the ShapeCollection of the worksheet
                ShapeCollection shapes = worksheet.Shapes;

                // Define common dimensions
                int height = 80;
                int width = 150;

                // Add a rectangle shape
                // Parameters: upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height, width
                Shape rectangle = shapes.AddRectangle(2, 0, 2, 0, height, width);
                rectangle.Text = "Rectangle";
                rectangle.Fill.FillType = FillType.Solid;
                rectangle.Fill.SolidFill.Color = System.Drawing.Color.LightYellow;

                // Add a textbox shape
                Shape textBox = shapes.AddTextBox(6, 0, 2, 0, height, width);
                textBox.Text = "This is a TextBox";
                textBox.Fill.FillType = FillType.Solid;
                textBox.Fill.SolidFill.Color = System.Drawing.Color.LightCyan;

                // Add an oval shape
                Shape oval = shapes.AddOval(10, 0, 2, 0, height, width);
                oval.Text = "Oval";
                oval.Fill.FillType = FillType.Solid;
                oval.Fill.SolidFill.Color = System.Drawing.Color.LightGreen;

                // Group the three shapes together
                Shape[] shapesToGroup = new Shape[] { rectangle, textBox, oval };
                GroupShape group = shapes.Group(shapesToGroup);

                // Set a name for the group (optional, helps identification)
                group.Name = "MyShapeGroup";

                // Change the placement to free floating so it can be moved independently
                group.Placement = PlacementType.FreeFloating;

                // Move the entire group to a new location
                // The Top and Left properties are in pixels relative to the worksheet grid
                group.Top = 200;   // Move down 200 pixels from the top of the worksheet
                group.Left = 300;  // Move right 300 pixels from the left of the worksheet

                // Optionally, you can resize the group as a whole
                group.Height = 250;
                group.Width = 400;

                // Save the workbook to a file
                string outputPath = Path.Combine(Environment.CurrentDirectory, "GroupedShapesDemo.xlsx");
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to: {outputPath}");
            }
            catch (Exception ex)
            {
                // Output any errors that occur during processing
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}