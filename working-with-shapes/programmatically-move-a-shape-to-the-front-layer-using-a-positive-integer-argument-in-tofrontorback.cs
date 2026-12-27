// Title: Bring a worksheet shape to the front layer using Shape.ToFrontOrBack(positive integer) in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# move shape to front layer with ToFrontOrBack | How to change Z-order of overlapping shapes in an Excel workbook using Aspose.Cells | C# example of bringing a rectangle shape to the front in Aspose.Cells | Using ToFrontOrBack method to reorder shapes in an Aspose.Cells worksheet | Set shape Z-index to front programmatically with Aspose.Cells .NET | Move Excel shape forward two positions with Aspose.Cells API
// Tags: Shape.ToFrontOrBack Z-order manipulation Aspose.Cells | bring worksheet shape to front Aspose.Cells .NET | reorder overlapping rectangle shapes Excel Aspose.Cells | move shape forward two positions C# Aspose.Cells | set shape front layer in Xlsx workbook Aspose.Cells

using System;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeFrontLayerDemo
{
    // The example creates a new workbook, adds two overlapping rectangle shapes to the first worksheet, sends the second shape to the back with ToFrontOrBack(-1) and then brings it to the front layer by calling ToFrontOrBack(2). The workbook is saved as an .xlsx file.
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
                // Shape 1 (background)
                Shape shape1 = worksheet.Shapes.AddRectangle(
                    5,   // topRow
                    0,   // top offset (pixels)
                    2,   // leftColumn
                    0,   // left offset (pixels)
                    100, // height (pixels)
                    200  // width (pixels)
                );

                shape1.Name = "BackgroundRect";
                shape1.Fill.SolidFill.Color = System.Drawing.Color.LightGray;
                shape1.Line.Weight = 1;
                shape1.Line.DashStyle = MsoLineDashStyle.Solid;

                // Shape 2 (foreground) – initially placed behind shape1 in Z‑order
                Shape shape2 = worksheet.Shapes.AddRectangle(
                    6,   // topRow
                    0,   // top offset (pixels)
                    3,   // leftColumn
                    0,   // left offset (pixels)
                    100, // height (pixels)
                    200  // width (pixels)
                );

                shape2.Name = "ForegroundRect";
                shape2.Fill.SolidFill.Color = System.Drawing.Color.CornflowerBlue;
                shape2.Line.Weight = 2;
                shape2.Line.DashStyle = MsoLineDashStyle.Solid;

                // Send shape2 to the back, then bring it to the front
                shape2.ToFrontOrBack(-1); // move to back
                shape2.ToFrontOrBack(2);  // move forward two positions (to front)

                // Save the workbook
                string outputPath = "ShapeFrontLayerDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'.");
                Console.WriteLine("Shape2 was moved to the front layer using ToFrontOrBack(2).");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
