// Title: How to group a picture, rectangle, and text box into a locked GroupShape with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# group picture rectangle textbox and lock the group | Create a locked shape group in an Excel worksheet using Aspose.Cells .NET API | Prevent grouped shapes from moving when the sheet is protected with Aspose.Cells | Add picture, rectangle and text box then group them programmatically in Aspose.Cells | Set IsLocked on a GroupShape in Aspose.Cells C# example
// Tags: group shapes programmatically Aspose.Cells | lock GroupShape Excel Aspose.Cells | add picture shape Aspose.Cells | add rectangle shape Aspose.Cells | add text box shape Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupShapesDemo
{
    // The sample creates a new workbook, inserts a rectangle, a text box, and a picture onto the first worksheet, groups these three shapes into a single GroupShape, locks the group to stop movement or resizing, applies a light gray fill as a visual cue, and saves the file as GroupedShapes.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the picture file that will be added to the worksheet.
            // Ensure that this file exists in the same folder as the executable
            // or provide a full absolute path.
            const string picturePath = "sample.jpg";

            if (!File.Exists(picturePath))
            {
                Console.WriteLine($"Error: Picture file \"{picturePath}\" not found.");
                return;
            }

            try
            {
                // 1. Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // 2. Get the ShapeCollection for the worksheet.
                ShapeCollection shapes = worksheet.Shapes;

                // 3. Add a rectangle shape.
                //    Parameters: upperLeftRow, top (pixel offset), upperLeftColumn, left (pixel offset), height, width
                int rectRow = 2;
                int rectCol = 2;
                int rectTop = 0;
                int rectLeft = 0;
                int rectHeight = 80;
                int rectWidth = 150;
                Shape rectangle = shapes.AddRectangle(rectRow, rectTop, rectCol, rectLeft, rectHeight, rectWidth);
                rectangle.AlternativeText = "Rectangle Shape";

                // 4. Add a text box shape.
                //    Parameters are the same as AddRectangle.
                int txtRow = 6;
                int txtCol = 2;
                int txtTop = 0;
                int txtLeft = 0;
                int txtHeight = 60;
                int txtWidth = 200;
                Shape textBox = shapes.AddTextBox(txtRow, txtTop, txtCol, txtLeft, txtHeight, txtWidth);
                textBox.Text = "Sample Text Box";
                textBox.AlternativeText = "Text Box Shape";

                // 5. Add a picture shape.
                //    Parameters: upperLeftRow, upperLeftColumn, picture stream, height, width
                int picRow = 10;
                int picCol = 2;
                int picHeight = 100;
                int picWidth = 100;
                Shape picture;
                using (FileStream fs = new FileStream(picturePath, FileMode.Open, FileAccess.Read))
                {
                    picture = shapes.AddPicture(picRow, picCol, fs, picHeight, picWidth);
                }
                picture.AlternativeText = "Picture Shape";

                // 6. Group the three shapes.
                //    The shapes must be part of the same ShapeCollection and not already grouped.
                Shape[] shapesToGroup = new Shape[] { rectangle, textBox, picture };
                GroupShape group = shapes.Group(shapesToGroup);
                group.Name = "MyGroupedShape";
                group.AlternativeText = "Group containing rectangle, text box, and picture";

                // 7. Lock the group so it cannot be moved or resized when the sheet is protected.
                //    The IsLocked property is inherited from the Shape class.
                group.IsLocked = true;

                // Optional: set a visual cue that the group is locked (e.g., a light gray fill).
                group.Fill.FillType = FillType.Solid;
                group.Fill.SolidFill.Color = System.Drawing.Color.LightGray;

                // 8. Save the workbook.
                const string outputPath = "GroupedShapes.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
