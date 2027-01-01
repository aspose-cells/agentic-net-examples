using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Add a rectangle shape that will be overlapped by the textbox
            // Parameters: topRow, top (pixel offset), leftColumn, left (pixel offset), height, width
            Shape rectangle = worksheet.Shapes.AddRectangle(
                5,   // upper left row index
                0,   // vertical offset in pixels
                5,   // upper left column index
                0,   // horizontal offset in pixels
                200, // height in pixels
                200  // width in pixels
            );

            rectangle.Fill.FillType = FillType.Solid;
            rectangle.Fill.SolidFill.Color = System.Drawing.Color.LightGray;
            rectangle.Line.Weight = 1;

            // Add a textbox that overlaps the rectangle
            // Parameters: upperLeftRow, upperLeftColumn, height, width
            int textboxIndex = worksheet.TextBoxes.Add(6, 6, 180, 180);
            TextBox textbox = worksheet.TextBoxes[textboxIndex];
            textbox.Text = "Front TextBox";
            textbox.Font.Size = 14;
            textbox.Font.IsBold = true;
            textbox.Font.Color = System.Drawing.Color.Blue;
            textbox.Fill.SolidFill.Color = System.Drawing.Color.Yellow;

            // Bring the textbox to the front of all shapes by setting its Z-order
            int maxZOrder = 0;
            foreach (Shape shape in worksheet.Shapes)
            {
                if (shape.ZOrderPosition > maxZOrder)
                    maxZOrder = shape.ZOrderPosition;
            }
            textbox.ZOrderPosition = maxZOrder + 1; // place it above the current highest

            // Save the workbook to a file
            string outputPath = "TextboxZOrderDemo.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}