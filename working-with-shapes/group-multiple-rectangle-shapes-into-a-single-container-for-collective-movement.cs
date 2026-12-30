using System;
using System.Collections.Generic;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace GroupRectangleShapesDemo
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

                // -----------------------------------------------------------------
                // 1. Add individual rectangle shapes to the worksheet
                // -----------------------------------------------------------------
                Shape rect1 = sheet.Shapes.AddRectangle(2, 2, 0, 0, 80, 40);
                rect1.Name = "Rect1";
                rect1.AlternativeText = "First rectangle";

                Shape rect2 = sheet.Shapes.AddRectangle(4, 4, 0, 0, 80, 40);
                rect2.Name = "Rect2";
                rect2.AlternativeText = "Second rectangle";

                Shape rect3 = sheet.Shapes.AddRectangle(6, 6, 0, 0, 80, 40);
                rect3.Name = "Rect3";
                rect3.AlternativeText = "Third rectangle";

                // -----------------------------------------------------------------
                // 2. Collect the rectangles for collective movement
                // -----------------------------------------------------------------
                List<Shape> rectangles = new List<Shape> { rect1, rect2, rect3 };

                // -----------------------------------------------------------------
                // 3. Move all rectangles together by adjusting their positions
                // -----------------------------------------------------------------
                foreach (Shape shape in rectangles)
                {
                    shape.Left += 150; // move right
                    shape.Top += 80;   // move down
                }

                // -----------------------------------------------------------------
                // 4. Save the workbook
                // -----------------------------------------------------------------
                string outFile = "GroupedRectangles.xlsx";
                workbook.Save(outFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}