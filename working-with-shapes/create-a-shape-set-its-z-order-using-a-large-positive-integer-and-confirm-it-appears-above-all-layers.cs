// Title: Bring a worksheet shape to the front by assigning int.MaxValue to its Z‑order using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set shape Z-order to bring it to front | how to use ToFrontOrBack with int.MaxValue in Aspose.Cells | move overlapping rectangle to top layer in Excel with Aspose.Cells .NET | C# example for bringing a worksheet shape forward using Aspose.Cells | set large Z-order value for Excel shape with Aspose.Cells API
// Tags: Aspose.Cells ToFrontOrBack Z-order | C# worksheet shape layering | Excel shape front ordering Aspose.Cells | int.MaxValue Z-order Aspose.Cells | overlapping shapes ordering .NET

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ZOrderDemo
{
    // This C# example creates a workbook, adds two overlapping rectangle shapes, and uses the ToFrontOrBack method with int.MaxValue to move the red rectangle to the front of the Z‑order. The workbook is saved as ZOrderDemo.xlsx, and console output confirms the shape ordering.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Add two overlapping rectangle shapes
                // Shape 1 – Red rectangle
                Shape redRect = worksheet.Shapes.AddRectangle(2, 0, 2, 0, 120, 200);
                redRect.Fill.FillType = FillType.Solid;
                redRect.Fill.SolidFill.Color = System.Drawing.Color.Red;
                redRect.Line.Weight = 2;
                redRect.Line.DashStyle = MsoLineDashStyle.Solid;

                // Shape 2 – Blue rectangle (partially over the red one)
                Shape blueRect = worksheet.Shapes.AddRectangle(3, 0, 3, 0, 120, 200);
                blueRect.Fill.FillType = FillType.Solid;
                blueRect.Fill.SolidFill.Color = System.Drawing.Color.Blue;
                blueRect.Line.Weight = 2;
                blueRect.Line.DashStyle = MsoLineDashStyle.Solid;

                // Bring the red rectangle to the front using a large positive integer
                int largePositiveOrder = int.MaxValue;
                redRect.ToFrontOrBack(largePositiveOrder);

                // Save the workbook
                string outputPath = "ZOrderDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                // Confirmation output
                Console.WriteLine("Created two overlapping shapes.");
                Console.WriteLine($"Red rectangle (ID {redRect.CreateId}) moved to front with ToFrontOrBack({largePositiveOrder}).");
                Console.WriteLine($"Blue rectangle (ID {blueRect.CreateId}) remains behind.");
                Console.WriteLine($"Workbook saved to '{outputPath}'. Open the file to verify that the red rectangle is on top of the blue one.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
