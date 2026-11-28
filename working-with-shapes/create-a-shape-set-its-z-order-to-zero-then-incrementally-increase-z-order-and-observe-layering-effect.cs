// Title: Control Excel shape Z‑order with Aspose.Cells for .NET: send to back and bring forward stepwise (C#)
// Common Searches: how to send a shape to the back in an Excel file using Aspose.Cells C# | incrementally change Z order of overlapping shapes with Aspose.Cells ToFrontOrBack method | C# example of moving Excel rectangle shapes forward and backward using Aspose.Cells | Aspose.Cells shape layering demonstration saving each Z‑order step | set shape Z‑order to zero then increase in Aspose.Cells workbook
// Tags: Aspose.Cells shape Z-order manipulation | C# ToFrontOrBack method example | Excel overlapping shapes ordering | Aspose.Cells workbook shape layering | adjust shape front/back positions .NET

using System;
using System.Drawing;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ZOrderDemo
{
    // The sample creates a workbook, adds two overlapping rectangle shapes, and uses the Shape.ToFrontOrBack method with negative and positive offsets to send the red shape to the back, move the blue shape forward stepwise, and finally bring the red shape forward, saving the workbook after each change to illustrate the Z‑order effect.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Add two overlapping rectangle shapes
                // Shape 1 – Red rectangle
                Shape shape1 = sheet.Shapes.AddRectangle(
                    topRow: 2, top: 0,
                    leftColumn: 2, left: 0,
                    height: 120, width: 200);
                shape1.Fill.FillType = FillType.Solid;
                shape1.Fill.SolidFill.Color = Color.Red;
                shape1.Line.Weight = 2;
                shape1.Line.DashStyle = MsoLineDashStyle.Solid;

                // Shape 2 – Blue rectangle (will be moved in Z‑order)
                Shape shape2 = sheet.Shapes.AddRectangle(
                    topRow: 4, top: 0,
                    leftColumn: 4, left: 0,
                    height: 120, width: 200);
                shape2.Fill.FillType = FillType.Solid;
                shape2.Fill.SolidFill.Color = Color.Blue;
                shape2.Line.Weight = 2;
                shape2.Line.DashStyle = MsoLineDashStyle.Solid;

                Console.WriteLine("Initial shapes added. Shape1 (Red) is behind Shape2 (Blue) by default.");

                // -----------------------------------------------------------------
                // Step 1 – Send Shape1 to the very back (Z‑order = 0)
                // -----------------------------------------------------------------
                // Negative value moves the shape toward the back.
                shape1.ToFrontOrBack(-10);
                Console.WriteLine("Step 1: Shape1 sent to back (Z‑order set to lowest).");
                workbook.Save("ZOrder_Step1_Back.xlsx");

                // -----------------------------------------------------------------
                // Step 2 – Bring Shape2 one level forward
                // -----------------------------------------------------------------
                shape2.ToFrontOrBack(1);
                Console.WriteLine("Step 2: Shape2 moved one position forward in Z‑order.");
                workbook.Save("ZOrder_Step2_Forward1.xlsx");

                // -----------------------------------------------------------------
                // Step 3 – Bring Shape2 another level forward (now on top)
                // -----------------------------------------------------------------
                shape2.ToFrontOrBack(1);
                Console.WriteLine("Step 3: Shape2 moved another position forward (now on top).");
                workbook.Save("ZOrder_Step3_Forward2.xlsx");

                // -----------------------------------------------------------------
                // Step 4 – Bring Shape1 forward to sit above Shape2
                // -----------------------------------------------------------------
                shape1.ToFrontOrBack(2);
                Console.WriteLine("Step 4: Shape1 brought forward two positions (now on top).");
                workbook.Save("ZOrder_Step4_Shape1OnTop.xlsx");

                Console.WriteLine("All steps completed. Check the generated Excel files to observe the layering effect.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
